#Region "LIBRARIES"

' Standard Libraries
Imports System.Data.SqlClient

' Customize Libraries
Imports ZLibrary
Imports ZLibrary.mGlobal
Imports ZSelection
Imports System.Windows.Forms
Imports System.IO
Imports System.Drawing
Imports System.Drawing.Printing

#End Region

Public Class z18POS

    Public Sub pShowPanelImage(ByVal pPicBox As PictureBox, pPath As String, pFilename As String)
        Try
            If Not pPath.EndsWith("\") Then pPath = pPath & "\"

            If File.Exists(pPath & pFilename) = False Then
                Exit Sub
            End If

            pPicBox.Image = Drawing.Image.FromFile(pPath & pFilename)
        Catch ex As Exception
            MsgBox("<z18POS.pShowPanelImage> " & ex.Message)
        End Try
    End Sub

    Public Sub pShowPanelLabel(ByVal pPicBox As PictureBox, ByVal pLabel As String, ByVal x As Single, y As Single, ByVal pFontStyle As Font, Optional ByVal pFontColor As String = "")
        Try
            If pFontColor = "" Then
                Dim NB As New SolidBrush(Color.FromArgb(64, 192, 255, 255))
                NB.Color = Color.FromArgb(255, 0, 0, 0)
                pPicBox.CreateGraphics.DrawString(pLabel, pFontStyle, NB, x, y)
            Else
                Dim NB As New SolidBrush(Color.FromArgb(Val(pFontColor)))
                'NB.Color = Color.FromArgb(255, 0, 0, 0)
                NB.Color = Color.FromArgb(Val(pFontColor))
                pPicBox.CreateGraphics.DrawString(pLabel, pFontStyle, NB, x, y)
            End If

        Catch ex As Exception
            MsgBox("<z18POS.pShowPanelLabel> " & ex.Message)
        End Try
    End Sub

    Public Sub pViewPOSSalesDetail()
        Try
            vpSearchItem1 = "SELECT m02POSSalesDet.*, m02POSSales.SalesDate,m02POSSales.Location,m02POSSales.POSID,m02POSSales.CustID,m02POSSales.Status,m02POSSales.StaffID,m02POSSales.SalesStaff " & _
                   " From m02POSSalesDet,m02POSSales WHERE m02POSSalesDet.SalesNo=m02POSSales.SalesNo "
        Catch ex As Exception
            MsgBox("<z18POS.pViewPOSSalesDetail> " & ex.Message)
        End Try
    End Sub

    Public Function m02POSSalesDet_StockQuantity(ByVal vSalesNo As String) As Decimal
        m02POSSalesDet_StockQuantity = 0
        Try
            Dim vRsTemp As New DataSet
            vRsTemp = cls00Connection.getDataSet("SELECT SUM(Quantity) as SQty FROM m02POSSalesDet WHERE SalesNo = '" & cls00Regional.String_Filter(vSalesNo) & "' " & _
                "AND RefType IN (SELECT StockID FROM m14Stock )")
            If RowCount(vRsTemp) <= 0 Then
                m02POSSalesDet_StockQuantity = 0
            Else
                m02POSSalesDet_StockQuantity = Val(GetDsValue(vRsTemp, "SQty"))
            End If
            vRsTemp.Clear()
            vRsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z18POS.m02POSSalesDet_StockQuantity> " & ex.Message)
        End Try
    End Function

    Public Function m02POSSalesDet_Value(ByVal vSalesNo As String) As Decimal
        m02POSSalesDet_Value = 0
        Try
            Dim vRsTemp As New DataSet
            vRsTemp = cls00Connection.getDataSet("SELECT SUM(Value) as SaValue FROM m02POSSalesDet WHERE SalesNo = '" & cls00Regional.String_Filter(vSalesNo) & "'")
            If RowCount(vRsTemp) <= 0 Then
                m02POSSalesDet_Value = 0
            Else
                m02POSSalesDet_Value = Val(GetDsValue(vRsTemp, "SaValue"))
            End If
            vRsTemp.Clear()
            vRsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z18POS.m02POSSalesDet_Value> " & ex.Message)
        End Try
    End Function

    Public Function m18Member_Name(ByVal pMemberID As String) As String
        m18Member_Name = "'"
        Try
            Dim vRsTemp As DataSet
            vRsTemp = New DataSet

            vRsTemp = cls00Connection.getDataSet("SELECT Name FROM m18Member WHERE ID = '" & _
                cls00Regional.String_Filter(pMemberID) & "'")

            If RowCount(vRsTemp) > 0 Then
                m18Member_Name = GetDsValue(vRsTemp, "Name")
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function m18Member_Type(ByVal pMemberID As String) As String
        m18Member_Type = "'"
        Try
            Dim vRsTemp As DataSet
            vRsTemp = New DataSet

            vRsTemp = cls00Connection.getDataSet("SELECT MemberType FROM m18Member WHERE ID = '" & _
                cls00Regional.String_Filter(pMemberID) & "'")

            If RowCount(vRsTemp) > 0 Then
                m18Member_Type = GetDsValue(vRsTemp, "MemberType")
            End If
        Catch ex As Exception
            MsgBox("<z18POS.m18Member_Type> " & ex.Message)
        End Try
    End Function

    Public Function m18Voucher_isExists(ByVal pVoucherNo As String) As Boolean
        m18Voucher_isExists = False
        Dim dsTemp As DataSet = cls00Connection.getDataSet("select * from m18Voucher where VoucherNumber='" & cls00Regional.String_Filter(pVoucherNo) & "'")
        If RowCount(dsTemp) > 0 Then
            m18Voucher_isExists = true
        End If

        dsTemp.Clear()
        dsTemp.Dispose()

    End Function

    Public Function m18Member_isNricExists(ByVal pNric As String) As Boolean
        m18Member_isNricExists = False
        Dim dsTemp As DataSet = cls00Connection.getDataSet("select * from m18Member where NRIC='" & cls00Regional.String_Filter(pNric) & "'")
        If RowCount(dsTemp) > 0 Then
            m18Member_isNricExists = True
        End If

        dsTemp.Clear()
        dsTemp.Dispose()

    End Function

    Public Function m18Voucher_getExpiryDate(ByVal pVoucherNo As String) As String
        m18Voucher_getExpiryDate = ""
        Dim dsTemp As DataSet = cls00Connection.getDataSet("select * from m18Voucher where VoucherNumber='" & cls00Regional.String_Filter(pVoucherNo) & "'")
        If RowCount(dsTemp) > 0 Then
            Dim expDate As String = GetDsValue(dsTemp, "ExpiryDate")
            If IsDate(expDate) Then
                m18Voucher_getExpiryDate = CDate(expDate).ToShortDateString
            End If
        End If

        dsTemp.Clear()
        dsTemp.Dispose()

    End Function

    Public Function m18Voucher_getAmount(ByVal pVoucherNo As String) As String
        m18Voucher_getAmount = ""
        Dim dsTemp As DataSet = cls00Connection.getDataSet("select * from m18Voucher where VoucherNumber='" & cls00Regional.String_Filter(pVoucherNo) & "'")
        If RowCount(dsTemp) > 0 Then
            Dim ValueBase As Decimal = Format2Value(GetDsValue(dsTemp, "ValueBase"))
            If IsNumeric(ValueBase) Then
                m18Voucher_getAmount = ValueBase
            End If
        End If

        dsTemp.Clear()
        dsTemp.Dispose()

    End Function

    Public Sub Print_ARIN_POS(ByVal pVouchernumber As String, Optional ByVal pIsDirectPrint As Boolean = False)
        Try
            Dim strStatus As String = "", strReport As String
            strReport = "\02AR00.rpt"

            Dim ds As DataSet
            ds = cls00Connection.getDataSet("SELECT * FROM m02Sales WHERE VoucherNumber='" & cls00Regional.String_Filter(pVouchernumber) & "'")
            If RowCount(ds) <= 0 Then Exit Sub

            If GetDsValue(ds, "DocType") = "ARSJ" Then
                strReport = "\02ARSJ00.RPT"
            End If

            ' Initialize Table Logon Info for crystal report
            If cls00Common.Report_Init(vpReportDocument, strReport) = False Then Exit Sub

            vpReportDocument.SetParameterValue("pVoucherNumber", pVouchernumber)
            vpReportDocument.SetParameterValue("pGstRegNos", vppGstRegNos)
            vpReportDocument.SetParameterValue("pCompanyRoc", vppCompanyRoc)

            If GetDsValue(ds, "PostStatus") = "V" Then
                strStatus = "V O I D !"
            End If

            vpReportDocument.SetParameterValue("pStatus", strStatus)
            vpReportDocument.SetParameterValue("pDollars", Trim$(cls00Regional.Num_String(Val(GetDsValue(ds, "AppliedOriginal")), 1)))

            ds.Clear()
            ds.Dispose()

            If vppRptARINSize <> "" Then
                Dim oPS As New Drawing.Printing.PrinterSettings
                Dim docToPrint As New Drawing.Printing.PrintDocument
                docToPrint.PrinterSettings.PrinterName = oPS.PrinterName
                Dim rawKind As Integer
                For i = 0 To docToPrint.PrinterSettings.PaperSizes.Count - 1
                    If docToPrint.PrinterSettings.PaperSizes(i).PaperName.ToUpper = vppRptARINSize.ToUpper Then
                        vpReportDocument.PrintOptions.PaperSize = docToPrint.PrinterSettings.PaperSizes(i).RawKind
                        Exit For
                    End If
                Next
            End If

            If vppPrinterNameCustomerInvoice <> "" Then
                Dim printer As String = cls00Print.GetPrinter(vppPrinterNameCustomerInvoice)
                If printer = "" Then
                    MessageBox.Show("Error Printer Setting ")
                    Exit Sub
                End If
                vpReportDocument.PrintOptions.PrinterName = printer
            End If

            If pIsDirectPrint Or Not vppSalesInvoicePrintPreview Then
                vpReportDocument.PrintToPrinter(1, False, 0, 0)
                If Not pIsDirectPrint Then MsgBox("Print Successful")
            Else

                If vppRptARINSize <> "" Or vppPrinterNameCustomerInvoice <> "" Then
                    Dim F00REPORT As New F00REPORT
                    F00REPORT.crvReport.ReportSource = vpReportDocument
                    For Each control In F00REPORT.crvReport.Controls
                        If TypeOf control Is System.Windows.Forms.ToolStrip Then
                            Dim tsNewItem As ToolStripItem = DirectCast(control, ToolStrip).Items.Add("")
                            tsNewItem.ToolTipText = "Print"
                            Dim img As Image = My.Resources.printer_32
                            tsNewItem.Image = img
                            DirectCast(control, ToolStrip).Items.Insert(1, tsNewItem)
                            AddHandler tsNewItem.Click, AddressOf pReportNewItem_Click
                        End If
                    Next
                    F00REPORT.crvReport.ShowPrintButton = False
                    F00REPORT.ShowDialog()
                Else
                    Dim F00REPORT As New F00REPORT
                    F00REPORT.crvReport.ReportSource = vpReportDocument ' Set the Crystal Report -> Report Source

                    F00REPORT.ShowDialog() ' Print report in Crystal Report Viewer
                    vpReportDocument.Close()
                End If

            End If

        Catch ex As Exception
            MsgBox("<z18POS.Print_ARIN_POS> " & ex.Message)
        End Try
    End Sub

End Class
