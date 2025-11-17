Imports ZSelection
Public Class z14StockDocuments

#Region "GRN"

    Public Sub Print_GRN(ByVal pGRNote As String)
        Try
            Dim strReport As String
            Dim vDs14GRN As New DataSet

            vDs14GRN = cls00Connection.getDataSet("SELECT * FROM m14GRN WHERE GRNote = '" & cls00Regional.String_Filter(pGRNote) & "' ")
            If RowCount(vDs14GRN) <= 0 Then Exit Sub

            strReport = "\14GRN00.RPT"

            Call cls00Common.Report_Init(vpReportDocument, strReport)

            vpReportDocument.SetParameterValue("pGrNote", pGRNote)

            ' Initialize Table Logon Info for crystal report
            vDs14GRN.Clear()
            vDs14GRN.Dispose()

            Dim Printing As New F00REPORT
            Printing.crvReport.ReportSource = vpReportDocument ' Set the Crystal Report -> Report Source
            Printing.ShowDialog() ' Print report in Crystal Report Viewer
            Printing.Text = Printing.Text & "GRN REPORT "
            vpReportDocument.Close()
        Catch ex As Exception
            MsgBox("<z14StockDocuments.btnPrint_Click> " & ex.Message)
        End Try
    End Sub

    'finish
    Public Function m14GRN_Update_CheckError(ByVal pGrNote As String) As Boolean
        Try
            Dim vRs14GRNdet As New DataSet, LSsql As String
            m14GRN_Update_CheckError = False
            'Display the information
             Dim f00Prompt As New f00Prompt : With f00Prompt : .Enabled = False : .BtnYes.Visible = False : .btnNo.Visible = False : .ShowInTaskbar = False : .Show() : End With
            LSsql = "UPDATE m14GRNDet SET CE = '' WHERE GrNote = '" & cls00Regional.String_Filter(pGrNote) & "' "
            cls00Connection.UpdateData(LSsql)

            LSsql = "SELECT * FROM m14GRNDet WHERE GrNote = '" & cls00Regional.String_Filter(pGrNote) & "' "
            vRs14GRNdet = cls00Connection.getDataSet(LSsql)

            If RowCount(vRs14GRNdet) > 0 Then
                For i = 0 To RowCount(vRs14GRNdet) - 1
                    f00Prompt.lblDesc.Text = "Checking MS and IW Error!" & vbCrLf & vbCrLf & "Grn Note : " & pGrNote & vbCrLf & vbCrLf & "Stock ID : " & GetDsValue(vRs14GRNdet, "stockid", i) & vbCrLf & vbCrLf & "Item No : " & i + 1 & " of " & Val(RowCount(vRs14GRNdet))
                    f00Prompt.Refresh()
                    If GetDsValue(vRs14GRNdet, "subcode", i) = "STCK" Then
                        If cls14Stock.m14Stock_StockID_Exist(GetDsValue(vRs14GRNdet, "stockid", i)) = False Then
                            m14GRN_Update_CheckError = True
                            cls00Connection.UpdateData("update m14grndet set CE = 'MS' where code=" & GetDsValue(vRs14GRNdet, "code", i))
                        End If

                        If cls14Stock.m14Location_Exist(GetDsValue(vRs14GRNdet, "Location", i)) = False Then
                            m14GRN_Update_CheckError = True
                            cls00Connection.UpdateData("update m14grndet set CE = 'IW' where code=" & GetDsValue(vRs14GRNdet, "code", i))
                        End If
                    End If
                Next i
            End If
            vRs14GRNdet.Clear()
            vRs14GRNdet.Dispose()
            f00Prompt.Close() : f00Prompt.Dispose()
        Catch ex As Exception
            m14GRN_Update_CheckError = True
            MsgBox("<z14StockDocuments.m14GRN_Update_CheckError> " & ex.Message)
        End Try
    End Function
    'finish
    Public Function m14GRN_Update_CheckErrorunique(ByVal pGrNote As String) As Boolean
        Try
            Dim LSsql As String
            m14GRN_Update_CheckErrorunique = False
            Dim LrsGrndet As New DataSet
            Dim LrsGrndetitem As New DataSet
            'Display the information
            Dim f00Prompt As New f00Prompt : With f00Prompt : .Enabled = False : .BtnYes.Visible = False : .btnNo.Visible = False : .ShowInTaskbar = False : .Show() : End With
            LSsql = "SELECT * FROM m14GRNDet WHERE GrNote = '" & cls00Regional.String_Filter(pGrNote) & "' "
            LrsGrndet = cls00Connection.getDataSet(LSsql)

            If RowCount(LrsGrndet) > 0 Then
                For i = 0 To RowCount(LrsGrndet) - 1
                    f00Prompt.lblDesc.Text = "Checking UQ Error!" & vbCrLf & vbCrLf & "Grn Note : " & pGrNote & vbCrLf & vbCrLf & "Stock ID : " & GetDsValue(LrsGrndet, "stockid", i) & vbCrLf & vbCrLf & "Item No : " & i + 1 & " of " & Val(RowCount(LrsGrndet))
                    f00Prompt.Refresh()
                    If cls14Stock.m14Stock_UniqueID(GetDsValue(LrsGrndet, "stockid", i)) = "Y" Then
                        If GetDsValue(LrsGrndet, "subcode", i) = "STCK" Then
                            If cls14Stock.m14Stock_StockID_Exist(GetDsValue(LrsGrndet, "stockid", i)) = True Then
                                LSsql = " SELECT count(*) as NUM FROM m14GRNDETITEM where grnote= '" & GetDsValue(LrsGrndet, "grnote", i) & "' " & _
                                        " and StockID = '" & cls00Regional.String_Filter(GetDsValue(LrsGrndet, "stockid", i)) & "' " & _
                                        " and RefDetCode=" & val(GetDsValue(LrsGrndet, "code", i))
                                LrsGrndetitem = cls00Connection.getDataSet(LSsql)
                                If Val(GetDsValue(LrsGrndetitem, "num")) <> Math.Abs(Val(GetDsValue(LrsGrndet, "QtyIN", i))) Then
                                    m14GRN_Update_CheckErrorunique = True
                                    cls00Connection.UpdateData("update m14grndet set CE = 'UQ' where code=" & GetDsValue(LrsGrndet, "code", i))
                                End If
                            End If
                        End If
                    End If
                Next i
            End If
            LrsGrndet.Clear()
            LrsGrndet.Dispose()
            LrsGrndetitem.Clear()
            LrsGrndetitem.Dispose()
            f00Prompt.Close() : f00Prompt.Dispose()
        Catch ex As Exception
            m14GRN_Update_CheckErrorunique = True
            MsgBox("<z14StockDocuments.m14GRN_Update_CheckError> " & ex.Message)
        End Try
    End Function
    'finish    'Check GRN import PO UnitMs Conversion  error
    Public Function m14GRN_Update_CheckErrorUnitms(ByVal pGrNote As String) As Boolean
        Try
            Dim LSsql As String
            m14GRN_Update_CheckErrorUnitms = False
            Dim LrsGrndet As New DataSet
            Dim LrsGrndetitem As New DataSet
            'Display the information
            Dim f00Prompt As New f00Prompt : With f00Prompt : .Enabled = False : .BtnYes.Visible = False : .btnNo.Visible = False : .ShowInTaskbar = False : .Show() : End With
            LSsql = "SELECT * FROM m14GRNDet WHERE GrNote = '" & cls00Regional.String_Filter(pGrNote) & "' "
            LrsGrndet = cls00Connection.getDataSet(LSsql)
            If RowCount(LrsGrndet) > 0 Then
                For i = 0 To RowCount(LrsGrndet) - 1
                    f00Prompt.lblDesc.Text = "Checking UC Error!" & vbCrLf & vbCrLf & "Grn Note : " & pGrNote & vbCrLf & vbCrLf & "Stock ID : " & GetDsValue(LrsGrndet, "stockid", i) & vbCrLf & vbCrLf & "Item No : " & i + 1 & " of " & Val(RowCount(LrsGrndet))
                    f00Prompt.Refresh()
                    If GetDsValue(LrsGrndet, "oUnitMs", i) <> GetDsValue(LrsGrndet, "Unitms", i) And Val(GetDsValue(LrsGrndet, "UnitFactor", i)) <> 1 Then
                        If GetDsValue(LrsGrndet, "subcode", i) = "STCK" Then
                            If cls14Stock.m14Stock_StockID_Exist(GetDsValue(LrsGrndet, "stockid", i)) = True Then
                                LSsql = "SELECT * FROM m01UnitMsConv A,m01UnitMsConvDet b where a.code=b.convcode and a.unitMs1='" & _
                                cls00Regional.String_Filter(GetDsValue(LrsGrndet, "oUnitMs", i)) & "' and a.unitms2='" & _
                                cls00Regional.String_Filter(GetDsValue(LrsGrndet, "Unitms", i)) & "'and b.stockID='" & cls00Regional.String_Filter(GetDsValue(LrsGrndet, "stockid", i)) & "'"

                                LrsGrndetitem = cls00Connection.getDataSet(LSsql)
                                If RowCount(LrsGrndetitem) <= 0 Then
                                    m14GRN_Update_CheckErrorUnitms = True
                                    cls00Connection.UpdateData("update m14grndet set CE = 'UC' where code=" & GetDsValue(LrsGrndet, "code", i))
                                End If
                            End If
                        End If
                    End If
                Next i
            End If
            LrsGrndet.Clear()
            LrsGrndet.Dispose()
            LrsGrndetitem.Clear()
            LrsGrndetitem.Dispose()
            f00Prompt.Close() : f00Prompt.Dispose()
        Catch ex As Exception
            m14GRN_Update_CheckErrorUnitms = True
            MsgBox("<z14StockDocuments.m14GRN_Update_CheckErrorUnitms> " & ex.Message)
        End Try
    End Function

    Public Function m14GRN_Update_CheckErrorTrueQty(ByVal pGrNote As String, ByVal RERVType As String) As Boolean
        Try
            Dim LSsql As String
            m14GRN_Update_CheckErrorTrueQty = False

            Dim LrsGrndet As New DataSet
            Dim LrsGrndetitem As New DataSet
            'Display the information
            Dim f00Prompt As New f00Prompt : With f00Prompt : .Enabled = False : .BtnYes.Visible = False : .btnNo.Visible = False : .ShowInTaskbar = False : .Show() : End With
            LSsql = "SELECT * FROM m14GRNDet WHERE GrNote = '" & cls00Regional.String_Filter(pGrNote) & "' "
            LrsGrndet = cls00Connection.getDataSet(LSsql)

            If RowCount(LrsGrndet) > 0 Then
                For i = 0 To RowCount(LrsGrndet) - 1
                    f00Prompt.lblDesc.Text = "Checking NW AND NQ Error!" & vbCrLf & vbCrLf & "Grn Note : " & pGrNote & vbCrLf & vbCrLf & "Stock ID : " & GetDsValue(LrsGrndet, "stockid", i) & vbCrLf & vbCrLf & "Item No : " & i + 1 & " of " & Val(RowCount(LrsGrndet))
                    f00Prompt.Refresh()
                    Dim dsTemp As New DataSet
                    dsTemp = cls00Connection.getDataSet(" select chkGRNGINNoQty from m14location where location='" & cls00Regional.String_Filter(GetDsValue(LrsGrndet, "Location", i)) & "'")
                    If RowCount(dsTemp) > 0 Then
                        If DBNull2False(dsTemp.Tables(0).Rows(0)!chkGRNGINNoQty) = True Then
                            If GetDsValue(LrsGrndet, "subcode", i) = "STCK" And StockManualCost(GetDsValue(LrsGrndet, "stockid", i)) <> "Y" And ISSTOCK(GetDsValue(LrsGrndet, "stockid", i)) <> "N" Then

                                LSsql = "SELECT OnHand FROM m14StockOnhand WHERE STOCKID = '" & cls00Regional.String_Filter(GetDsValue(LrsGrndet, "stockid", i)) & "' AND Location='" & cls00Regional.String_Filter(GetDsValue(LrsGrndet, "Location", i)) & "' AND StkLoca='" & cls00Regional.String_Filter(GetDsValue(LrsGrndet, "stkloca", i)) & "' "
                                LrsGrndetitem = cls00Connection.getDataSet(LSsql)
                                If RowCount(LrsGrndetitem) <= 0 Then
                                    If RERVType = "RETN" Then
                                        m14GRN_Update_CheckErrorTrueQty = True
                                        cls00Connection.UpdateData("update m14grndet set CE = 'NW' where code=" & GetDsValue(LrsGrndet, "code", i))
                                    End If
                                Else
                                    If RERVType = "RECV" Then
                                        If Val(GetDsValue(LrsGrndetitem, "OnHand")) + Val(AllQtyin(GetDsValue(LrsGrndet, "stockid", i), pGrNote, GetDsValue(LrsGrndet, "Location", i), GetDsValue(LrsGrndet, "stkloca", i))) < 0 Then
                                            m14GRN_Update_CheckErrorTrueQty = True
                                            cls00Connection.UpdateData("update m14grndet set CE = 'NQ' where code=" & GetDsValue(LrsGrndet, "code", i))
                                        End If
                                    ElseIf RERVType = "RETN" Then
                                        If Val(GetDsValue(LrsGrndetitem, "OnHand")) + Val(AllQtyin(GetDsValue(LrsGrndet, "stockid", i), pGrNote, GetDsValue(LrsGrndet, "Location", i), GetDsValue(LrsGrndet, "stkloca", i))) < 0 Then
                                            m14GRN_Update_CheckErrorTrueQty = True
                                            cls00Connection.UpdateData("update m14grndet set CE = 'NQ' where code=" & GetDsValue(LrsGrndet, "code", i))
                                        End If
                                    End If
                                End If

                            End If
                        End If
                    End If
                    LrsGrndetitem.Clear()
                    LrsGrndetitem.Dispose()
                    dsTemp.Clear()
                    dsTemp.Dispose()
                Next i
            End If
            LrsGrndet.Clear()
            LrsGrndet.Dispose()
            f00Prompt.Close() : f00Prompt.Dispose()
        Catch ex As Exception
            m14GRN_Update_CheckErrorTrueQty = True
            MsgBox("<z14StockDocuments.m14GRN_Update_CheckErrorUnitms> " & ex.Message)
        End Try
    End Function

    Public Function StockManualCost(ByVal stockid As String) As String
        Try
            If stockid = "" Then StockManualCost = "" : Exit Function
            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("select ManualSlsCost from m14stock where stockid='" & cls00Regional.String_Filter(stockid) & "'")
            If RowCount(dsTemp) > 0 Then
                StockManualCost = GetDsValue(dsTemp, "ManualSlsCost")
            Else
                StockManualCost = ""
            End If
            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            StockManualCost = ""
            MsgBox("<z14StockDocuments.m14GRN_Update_CheckErrorUnitms> " & ex.Message)
        End Try
    End Function

    Private Function ISSTOCK(ByVal stockid As String) As String
        Try
            If stockid = "" Then ISSTOCK = "" : Exit Function
            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("select isstock from m14stock where stockid='" & cls00Regional.String_Filter(stockid) & "'")
            If RowCount(dsTemp) > 0 Then
                ISSTOCK = GetDsValue(dsTemp, "ISSTOCK")
            Else
                ISSTOCK = ""
            End If
            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            ISSTOCK = ""
            MsgBox("<z14StockDocuments.m14GRN_Update_CheckErrorUnitms> " & ex.Message)
        End Try
    End Function

    Private Function AllQtyin(ByVal stockid As String, ByVal DocNo As String, ByVal Location As String, ByVal stkloca As String) As Double
        Try
            If stockid = "" Or DocNo = "" Or Location = "" Or stkloca = "" Then AllQtyin = 0 : Exit Function
            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("select sum(QTYIN) AS SUMQTY from M14GRNDET where GRNOTE='" & cls00Regional.String_Filter(DocNo) & "'  and STOCKID='" & cls00Regional.String_Filter(stockid) & "' and location='" & cls00Regional.String_Filter(Location) & "' and stkloca='" & cls00Regional.String_Filter(stkloca) & "'")
            If RowCount(dsTemp) > 0 Then
                AllQtyin = Val(GetDsValue(dsTemp, "SUMQTY"))
            Else
                AllQtyin = 0
            End If
            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            AllQtyin = ""
            MsgBox("<z14StockDocuments.AllQtyin> " & ex.Message)
        End Try
    End Function

    Public Function m14GRN_Update_CheckErrorExistStkLoca(ByVal pGrNote As String) As Boolean
        Try
            Dim LSsql As String
            m14GRN_Update_CheckErrorExistStkLoca = False

            Dim LrsGrndet As New DataSet
            Dim LrsGrndetitem As New DataSet
            'Display the information
            Dim f00Prompt As New f00Prompt : With f00Prompt : .Enabled = False : .BtnYes.Visible = False : .btnNo.Visible = False : .ShowInTaskbar = False : .Show() : End With
            LSsql = "SELECT * FROM m14GRNDet WHERE GrNote = '" & cls00Regional.String_Filter(pGrNote) & "' "
            LrsGrndet = cls00Connection.getDataSet(LSsql)

            If RowCount(LrsGrndet) > 0 Then
                For i = 0 To RowCount(LrsGrndet) - 1
                    f00Prompt.lblDesc.Text = "Checking MS and IW Error!" & vbCrLf & vbCrLf & "Grn Note : " & pGrNote & vbCrLf & vbCrLf & "Stock ID : " & GetDsValue(LrsGrndet, "STOCKID", i) & vbCrLf & vbCrLf & "Item No : " & i + 1 & " of " & Val(RowCount(LrsGrndet))
                    f00Prompt.Refresh()
                    Dim dsTemp As New DataSet
                    dsTemp = cls00Connection.getDataSet(" select chkGRNGINChkLoca from m14location where location='" & cls00Regional.String_Filter(GetDsValue(LrsGrndet, "location", i)) & "'")
                    If RowCount(dsTemp) > 0 Then
                        If GetDsValue(dsTemp, "chkGRNGINChkLoca") <> "" Then
                            If GetDsValue(dsTemp, "chkGRNGINChkLoca") = True Then
                                If GetDsValue(LrsGrndet, "subcode", i) = "STCK" Then
                                    LSsql = " select * from m14StkLoca where location='" & cls00Regional.String_Filter(GetDsValue(LrsGrndet, "Location", i)) & "' and stkloca='" & cls00Regional.String_Filter(GetDsValue(LrsGrndet, "stkloca", i)) & "'"
                                    LrsGrndetitem = cls00Connection.getDataSet(LSsql)
                                    If RowCount(LrsGrndetitem) <= 0 Then
                                        m14GRN_Update_CheckErrorExistStkLoca = True
                                        cls00Connection.UpdateData("update m14grndet set CE = 'NL' where code=" & GetDsValue(LrsGrndet, "code", i))
                                    End If
                                End If
                            End If
                        End If

                    End If
                    dsTemp.Clear()
                    dsTemp.Dispose()
                Next i
            End If
            LrsGrndetitem.Clear()
            LrsGrndetitem.Dispose()
            LrsGrndet.Clear()
            LrsGrndet.Dispose()
            f00Prompt.Close() : f00Prompt.Dispose()
        Catch ex As Exception
            m14GRN_Update_CheckErrorExistStkLoca = ""
            MsgBox("<z14StockDocuments.AllQtyin> " & ex.Message)
        End Try
    End Function

    Public Sub m14GRN_Recal_ACM(ByVal vGrnote As String)
        Try
            Dim DsHeader As New DataSet
            DsHeader = cls00Connection.getDataSet("select  * from m14grn where grnote='" & vGrnote & "'")
            If RowCount(DsHeader) <= 0 Then Exit Sub
            cls14Stock.m14GRN_Recal_ACM(GetDsValue(DsHeader, "code"))

            DsHeader.Clear()
            DsHeader.Dispose()

        Catch ex As Exception
            MsgBox("<z14StockDocuments.m14GRN_Recal_ACM> " & ex.Message)
        End Try
    End Sub

    Public Sub m14GRN_Recal_ACM_Exchange(ByVal vGrnote As String)
        Try
            Using DsHeader = cls00Connection.getDataSet("select  * from m14grn where grnote='" & vGrnote & "'")
                If RowCount(DsHeader) > 0 Then
                    cls14Stock.m14GRN_Recal_ACM_Exchange(GetDsValue(DsHeader, "code"))
                End If
            End Using
        Catch ex As Exception
            MsgBox("<z14StockDocuments.m14GRN_Recal_ACM_Exchange> " & ex.Message)
        End Try
    End Sub

    Public Sub m14GRNdet_Recal_ACM(ByVal vGrnote As String)
        Try
            Using dsGRN = cls00Connection.getDataSet("Select code from m14GRN where GRNote='" & vGrnote & "'")
                If RowCount(dsGRN) > 0 Then
                    cls14Stock.m14GRNdet_Recal_ACM(GetDsValue(dsGRN, "Code"))
                End If
            End Using
        Catch ex As Exception
            MsgBox("<z14StockDocuments.m14GRNdet_Recal_ACM> " & ex.Message)
        End Try
    End Sub
#End Region

#Region "GTN"

    Public Sub Print_GTN(ByVal pGTNote)
        Try
            Dim strReport As String
            Dim vDs14GRN As New DataSet

            vDs14GRN = cls00Connection.getDataSet("SELECT * FROM m14GTN WHERE GTNote = '" & cls00Regional.String_Filter(pGTNote) & "' ")
            If RowCount(vDs14GRN) <= 0 Then Exit Sub

            strReport = "\14GTN00.RPT"

            Call cls00Common.Report_Init(vpReportDocument, strReport)

            vpReportDocument.SetParameterValue("pGTNote", pGTNote)

            ' Initialize Table Logon Info for crystal report
            vDs14GRN.Clear()
            vDs14GRN.Dispose()

            Dim Printing As New F00REPORT
            Printing.crvReport.ReportSource = vpReportDocument ' Set the Crystal Report -> Report Source
            Printing.ShowDialog() ' Print report in Crystal Report Viewer
            Printing.Text = Printing.Text & "GRN REPORT "
            vpReportDocument.Close()
        Catch ex As Exception
            MsgBox("<z14StockDocuments.Print_GTN> " & ex.Message)
        End Try
    End Sub

    Public Function m14GTN_Update_CheckError(ByVal pGtNote As String) As Boolean
        m14GTN_Update_CheckError = False
        Try
            Dim vDs14GTNdet As New DataSet, strSql As String

            strSql = "UPDATE m14GTNDet SET CE = '' WHERE GTNote = '" & cls00Regional.String_Filter(pGtNote) & "' "
            cls00Connection.UpdateData(strSql)

            strSql = "SELECT * FROM m14GTNDet WHERE GTNote = '" & cls00Regional.String_Filter(pGtNote) & "' "
            vDs14GTNdet = cls00Connection.getDataSet(strSql)

            If RowCount(vDs14GTNdet) > 0 Then
                For a = 0 To RowCount(vDs14GTNdet) - 1
                    If cls14Stock.StockID_Exist(GetDsValue(vDs14GTNdet, "StockID", a)) = False Then
                        m14GTN_Update_CheckError = True
                        strSql = "UPDATE m14GTNDet SET CE = 'MS' WHERE GTNote = '" & cls00Regional.String_Filter(pGtNote) & "' "
                        cls00Connection.UpdateData(strSql)
                    End If
                    If cls14Stock.m14Location_Exist(GetDsValue(vDs14GTNdet, "Location")) = False Then
                        m14GTN_Update_CheckError = True
                        strSql = "UPDATE m14GTNDet SET CE = 'IW' WHERE GTNote = '" & cls00Regional.String_Filter(pGtNote) & "' "
                        cls00Connection.UpdateData(strSql)
                    End If
                    If cls14Stock.m14Location_Exist(GetDsValue(vDs14GTNdet, "Location2")) = False Then
                        m14GTN_Update_CheckError = True
                        strSql = "UPDATE m14GTNDet SET CE = 'IW' WHERE GTNote = '" & cls00Regional.String_Filter(pGtNote) & "' "
                        cls00Connection.UpdateData(strSql)
                    End If
                Next a
            End If
        Catch ex As Exception
            MsgBox("<z14StockDocuments.m14GTN_Update_CheckError> " & ex.Message)
        End Try
    End Function

    Public Function m14GTN_Update_CheckErrorunique(ByVal pGtNote As String) As Boolean
        m14GTN_Update_CheckErrorunique = False
        Try
            Dim strSql As String
            Dim dsGTNDet As New DataSet
            Dim dsGTNDetItem As New DataSet

            strSql = "SELECT * FROM m14GtNDet WHERE GtNote = '" & cls00Regional.String_Filter(pGtNote) & "' "
            dsGTNDet = cls00Connection.getDataSet(strSql)

            For i = 0 To RowCount(dsGTNDet) - 1
                If cls14Stock.m14Stock_UniqueID(GetDsValue(dsGTNDet, "StockID", i)) = "Y" Then
                    If cls14Stock.m14Stock_StockID_Exist(GetDsValue(dsGTNDet, "StockID", i)) = True Then
                        strSql = "SELECT count(*) as NUM FROM m14GrNdetitem  WHERE GRNote= '" & _
                                 GetDsValue(dsGTNDet, "GTNote", i) & "' and StockID = '" & _
                                 GetDsValue(dsGTNDet, "StockID", i) & "' and RefDetCode =" & _
                                 Val(GetDsValue(dsGTNDet, "code", i))

                        dsGTNDetItem = cls00Connection.getDataSet(strSql)
                        If Val(GetDsValue(dsGTNDetItem, "Num")) <> Val(GetDsValue(dsGTNDet, "Qty", i)) Then
                            m14GTN_Update_CheckErrorunique = True
                            cls00Connection.UpdateData("UPDATE m14GtNDet SET CE='UQ' WHERE Code=" & GetDsValue(dsGTNDet, "Code", i))
                            vpRefType = GetDsValue(dsGTNDet, "StockID", i)
                            vpRefType2 = Val(GetDsValue(dsGTNDetItem, "Num"))
                            vpRefType3 = Val(GetDsValue(dsGTNDet, "Qty", i))
                        End If
                    End If
                End If
            Next i
            dsGTNDet.Clear()
            dsGTNDet.Dispose()

            dsGTNDetItem.Clear()
            dsGTNDetItem.Dispose()
        Catch ex As Exception
            MsgBox("<z14StockDocuments.m14GTN_Update_CheckErrorunique> " & ex.Message)
        End Try
    End Function

    Public Function m14GTN_Update_CheckErrorExistStkLoca(ByVal pGtNote As String) As Boolean
        m14GTN_Update_CheckErrorExistStkLoca = False
        Try
            Dim strSql As String
            Dim dsGTNDet As New DataSet
            Dim dsGTNDetItem As New DataSet

            strSql = "SELECT * FROM m14GTNDet WHERE GTNote = '" & cls00Regional.String_Filter(pGtNote) & "' "
            dsGTNDet = cls00Connection.getDataSet(strSql)
            For i = 0 To RowCount(dsGTNDet) - 1
                Dim dsTemp As New DataSet

                dsTemp = cls00Connection.getDataSet("SELECT chkGtnChkLoca FROM m14Location WHERE Location='" & GetDsValue(dsGTNDet, "Location", i) & "'")
                If RowCount(dsTemp) > 0 Then
                    If GetDsValue(dsTemp, "chkGtnChkLoca") = True Then
                        strSql = " SELECT * FROM m14StkLoca WHERE Location='" & GetDsValue(dsGTNDet, "Location", i) & "' AND StkLoca='" & GetDsValue(dsGTNDet, "StkLoca", i) & "'"
                        dsGTNDetItem = cls00Connection.getDataSet(strSql)
                        If RowCount(dsGTNDetItem) = 0 Then
                            m14GTN_Update_CheckErrorExistStkLoca = True
                            cls00Connection.UpdateData("UPDATE m14GTNDet SET CE='NL' WHERE Code=" & GetDsValue(dsGTNDet, "Code", i))
                        End If
                    End If
                    dsTemp.Clear()
                End If

                dsTemp = cls00Connection.getDataSet("SELECT chkGtnChkLoca FROM m14Location WHERE Location='" & GetDsValue(dsGTNDet, "Location2", i) & "'")
                If RowCount(dsTemp) > 0 Then
                    If GetDsValue(dsTemp, "chkGtnChkLoca") = True Then
                        strSql = " SELECT * FROM m14StkLoca WHERE Location='" & GetDsValue(dsGTNDet, "Location2", i) & "' and StkLoca='" & GetDsValue(dsGTNDet, "StkLoca2", i) & "'"
                        dsGTNDetItem = cls00Connection.getDataSet(strSql)
                        If RowCount(dsGTNDetItem) = 0 Then
                            m14GTN_Update_CheckErrorExistStkLoca = True
                            cls00Connection.UpdateData("UPDATE m14GTNDet SET CE='NL' WHERE Code=" & GetDsValue(dsGTNDet, "Code", i))
                        End If
                    End If
                End If
                dsTemp.Clear()
                dsTemp.Dispose()
            Next i
            dsGTNDet.Clear()
            dsGTNDet.Dispose()

            dsGTNDetItem.Clear()
            dsGTNDetItem.Dispose()
        Catch ex As Exception
            MsgBox("<z14StockDocuments.m14GTN_Update_CheckErrorExistStkLoca> " & ex.Message)
        End Try
        Exit Function
    End Function

    Public Function m14GTN_Update_CheckErrorTrueQty(ByVal pGtNote As String) As Boolean
        m14GTN_Update_CheckErrorTrueQty = False
        Try
            Dim strSql As String
            Dim dsGTNDet As New DataSet
            Dim dsGTNDetItem As New DataSet

            strSql = "SELECT * FROM m14GTNDet WHERE GTNote = '" & cls00Regional.String_Filter(pGtNote) & "' "
            dsGTNDet = cls00Connection.getDataSet(strSql)
            For i = 0 To RowCount(dsGTNDet) - 1
                Dim dsTemp As New DataSet
                dsTemp = cls00Connection.getDataSet("SELECT chkGtnNoQty FROM m14location WHERE Location='" & GetDsValue(dsGTNDet, "Location", i) & "'")
                If RowCount(dsTemp) > 0 Then
                    If GetDsValue(dsTemp, "chkGtnNoQty") = True Then
                        If StockManualCost(GetDsValue(dsGTNDet, "StockID", i)) <> "Y" And ISSTOCK(GetDsValue(dsGTNDet, "StockID", i)) <> "N" Then
                            strSql = "SELECT OnHand FROM m14StockOnhand WHERE STOCKID = '" & GetDsValue(dsGTNDet, "StockID", i) & "' AND Location='" & GetDsValue(dsGTNDet, "Location", i) & "' AND StkLoca='" & GetDsValue(dsGTNDet, "StkLoca", i) & "' "
                            dsGTNDetItem = cls00Connection.getDataSet(strSql)
                            If RowCount(dsGTNDetItem) = 0 Then
                                m14GTN_Update_CheckErrorTrueQty = True
                                cls00Connection.UpdateData("UPDATE m14GTNDet SET CE='NW' WHERE Code=" & GetDsValue(dsGTNDet, "Code", i))
                            Else
                                If Val(GetDsValue(dsGTNDetItem, "OnHand")) - Val(AllQty(GetDsValue(dsGTNDet, "StockID", i), pGtNote, GetDsValue(dsGTNDet, "Location", i), GetDsValue(dsGTNDet, "StkLoca", i))) < 0 Then
                                    m14GTN_Update_CheckErrorTrueQty = True
                                    cls00Connection.UpdateData("UPDATE m14GTNDet SET CE='NQ' WHERE Code=" & GetDsValue(dsGTNDet, "Code", i))
                                End If
                            End If
                        End If
                    End If
                End If
                dsTemp.Clear()
                dsTemp.Dispose()
            Next i
            dsGTNDet.Clear()
            dsGTNDet.Dispose()

            dsGTNDetItem.Clear()
            dsGTNDetItem.Dispose()
        Catch ex As Exception
            MsgBox("<z14StockDocuments.m14GTN_Update_CheckErrorTrueQty> " & ex.Message)
        End Try
    End Function

    Private Function AllQty(ByVal stockid As String, ByVal DocNo As String, ByVal Location As String, ByVal stkloca As String) As Double
        AllQty = 0
        Try
            If stockid = "" Or DocNo = "" Or Location = "" Or stkloca = "" Then AllQty = 0 : Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT SUM(QTY) AS SUMQTY FROM m14GTNDET WHERE GTNOTE='" & cls00Regional.String_Filter(DocNo) & "'  and STOCKID='" & cls00Regional.String_Filter(stockid) & "' and location='" & cls00Regional.String_Filter(Location) & "' and stkloca='" & cls00Regional.String_Filter(stkloca) & "'")
            If RowCount(dsTemp) > 0 Then
                AllQty = Val(GetDsValue(dsTemp, "SUMQTY"))
            Else
                AllQty = 0
            End If
            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z14StockDocuments.AllQty> " & ex.Message)
        End Try
    End Function

#End Region

End Class
