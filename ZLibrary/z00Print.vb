Imports ZLibrary
Imports System.IO
Imports ZSelection
Imports System.Windows.Forms
Imports System.Drawing
Imports Microsoft.VisualBasic.PowerPacks.Printing.Compatibility.VB6

Public Class z00Print

    Public Sub Print_m02Jrnv(ByVal pVoucherNumber As String)
        Try
            Dim vDs02Jrnv As New DataSet, vVoucherNumber As String
            Dim strStatus As String = "", strReport As String

            vDs02Jrnv = cls00Connection.getDataSet("SELECT * FROM m02Jrnv WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' ", vpConnStr)
            strReport = "\02JRNV00.RPT"

            If vDs02Jrnv.Tables(0).Rows.Count > 0 Then
                Call cls00Common.Report_Init(vpReportDocument, strReport)

                With vDs02Jrnv
                    vVoucherNumber = pVoucherNumber

                    vpReportDocument.SetParameterValue("pVoucherNumber", vVoucherNumber)
                    vpReportDocument.SetParameterValue("pGstRegNos", vppGstRegNos)
                    vpReportDocument.SetParameterValue("pCompanyRoc", vppCompanyRoc)

                    strStatus = ""
                    If cls00Regional.Nothing_toString(vDs02Jrnv.Tables(0).Rows(0)!PostStatus) = "V" Then
                        strStatus = "V O I D !"
                    Else
                        If Val(cls00Regional.Nothing_toString(vDs02Jrnv.Tables(0).Rows(0)!DifferenceBase)) <> 0 Then
                            strStatus = "O U T  O F  B A L A N C E !"
                        End If
                    End If
                    vpReportDocument.SetParameterValue("pStatus", strStatus)
                End With

                'Select Case vppRptJrnvSize
                '    Case "A5"
                '        crxReport.PaperSize = crPaperA5
                '        crxReport.PaperOrientation = crLandscape
                '    Case Else
                '        crxReport.PaperSize = crPaperA4
                '        crxReport.PaperOrientation = crPortrait
                'End Select

                Dim Printing As New F00REPORT
                Printing.crvReport.ReportSource = vpReportDocument ' Set the Crystal Report -> Report Source
                Printing.ShowDialog() ' Print report in Crystal Report Viewer
                vpReportDocument.Close()
            End If
        Catch ex As Exception
            MsgBox("<z00Print.Print_m02Jrnv> " & ex.Message)
        End Try
    End Sub

    Public Function Print_m02Recv(ByVal pVoucherNumber As String) As Boolean
        Try
            Dim vDs02Recv As New DataSet, vDs02RecvDist As New DataSet
            Dim vVoucherNumber As String, vDsDistStr As String, strStatus As String
            Dim strReport As String, vHaveDist As Boolean

            Print_m02Recv = False

            vDs02Recv = cls00Connection.getDataSet("SELECT * FROM m02Recv WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' ", vpConnStr)
            If vDs02Recv.Tables(0).Rows.Count <= 0 Then Exit Function

            vVoucherNumber = pVoucherNumber
            vDsDistStr = "SELECT * FROM m02RecvDet WHERE VoucherNumber = '" & vVoucherNumber & "'"
            vDs02RecvDist = cls00Connection.getDataSet(vDsDistStr, vpConnStr)
            vHaveDist = vDs02RecvDist.Tables(0).Rows.Count > 0

            If vHaveDist Then
                strReport = "\02RECV00.RPT"

            Else
                strReport = "\02RECV001.RPT"
            End If

            Call cls00Common.Report_Init(vpReportDocument, strReport)

            vpReportDocument.SetParameterValue("pVoucherNumber", vVoucherNumber)
            vpReportDocument.SetParameterValue("pGstRegNos", vppGstRegNos)
            vpReportDocument.SetParameterValue("pCompanyRoc", vppCompanyRoc)

            With vDs02Recv
                strStatus = ""
                If cls00Regional.Nothing_toString(vDs02Recv.Tables(0).Rows(0)!PostStatus) = "V" Then
                    strStatus = "V O I D !"
                Else
                    If Val(cls00Regional.Nothing_toString(vDs02Recv.Tables(0).Rows(0)!BaseAmount)) <> Val(cls00Regional.Nothing_toString(vDs02Recv.Tables(0).Rows(0)!AppliedBase)) Then
                        strStatus = "O U T  O F  B A L A N C E !"
                    End If
                End If
            End With
            vpReportDocument.SetParameterValue("pStatus", strStatus)
            If vHaveDist Then vpReportDocument.SetParameterValue("pGstSrRate", vppGstSrRate)

            'Select Case vppRptRecvSize
            '    Case "A5" : crxReport.PaperSize = crPaperA5 : crxReport.PaperOrientation = crLandscape
            '    Case "A4" : crxReport.PaperSize = crPaperA4 : crxReport.PaperOrientation = crPortrait
            '    Case Else : crxReport.PaperSize = crPaperUser : crxReport.PaperOrientation = crDefaultPaperOrientation
            'End Select

            'Dim Printing As New F00REPORT
            'Printing.crvReport.ReportSource = vpReportDocument ' Set the Crystal Report -> Report Source
            'Printing.ShowDialog() ' Print report in Crystal Report Viewer
            'vpReportDocument.Close()

            If vppRptRecvSize <> "" Then
                Dim oPS As New Drawing.Printing.PrinterSettings
                Dim docToPrint As New Drawing.Printing.PrintDocument
                docToPrint.PrinterSettings.PrinterName = oPS.PrinterName
                Dim rawKind As Integer
                For i = 0 To docToPrint.PrinterSettings.PaperSizes.Count - 1
                    If docToPrint.PrinterSettings.PaperSizes(i).PaperName.ToUpper = vppRptRecvSize.ToUpper Then
                        'rawKind = CInt(docToPrint.PrinterSettings.PaperSizes(i).GetType().GetField("kind", Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic).GetValue(docToPrint.PrinterSettings.PaperSizes(i)))
                        'vpReportDocument.PrintOptions.PaperSize = CType(rawKind, CrystalDecisions.Shared.PaperSize)
                        vpReportDocument.PrintOptions.PaperSize = docToPrint.PrinterSettings.PaperSizes(i).RawKind
                        Exit For
                    End If
                Next
            End If

            If vppRptRECVPreview = "N" Then
                vpReportDocument.PrintToPrinter(1, False, 0, 0)
                MsgBox("Print Successful")
            Else
                If vppRptRecvSize <> "" Then
                    Dim F00REPORT As New F00REPORT
                    F00REPORT.crvReport.ReportSource = vpReportDocument
                    For Each control In F00REPORT.crvReport.Controls
                        If TypeOf control Is System.Windows.Forms.ToolStrip Then
                            Dim tsNewItem As ToolStripItem = DirectCast(control, ToolStrip).Items.Add("")
                            tsNewItem.ToolTipText = "Print"
                            Dim img As Image = My.Resources.printer_32
                            tsNewItem.Image = img
                            DirectCast(control, ToolStrip).Items.Insert(1, tsNewItem)
                            AddHandler tsNewItem.Click, AddressOf tsNewItem_Click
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

            Print_m02Recv = True
        Catch ex As Exception
            MsgBox("<z00Print.Print_m02Recv> " & ex.Message)
            Print_m02Recv = False
        End Try
    End Function

    Private Sub tsNewItem_Click(ByVal sender As System.Object, ByVal e As System.EventArgs)
        vpReportDocument.PrintToPrinter(1, False, 0, 0)
    End Sub

    Public Function Print_m02Payable(ByVal pVoucherNumber As String, Optional ByVal pPrintOut As Boolean = False) As Boolean
        Try
            Dim strReport As String
            Print_m02Payable = False

            Dim vDs02Payable As DataSet, vVoucherNumber As String = pVoucherNumber, strStatus As String = ""
            vDs02Payable = cls00Connection.getDataSet("SELECT * FROM m02Payable WHERE VoucherNumber = '" & cls00Regional.String_Filter(vVoucherNumber) & "' ", vpConnStr)

            If vDs02Payable.Tables(0).Rows.Count <= 0 Then Exit Function
            If vpSec0207ViewPrice = False Then Exit Function

            vVoucherNumber = vDs02Payable.Tables(0).Rows(0)!VoucherNumber.ToString

            strReport = "\02AP00.RPT"

            ' Initialize Table Logon Info for crystal report
            Call cls00Common.Report_Init(vpReportDocument, strReport)

            vpReportDocument.SetParameterValue("pVoucherNumber", vVoucherNumber)
            vpReportDocument.SetParameterValue("pGstRegNos", vppGstRegNos)

            Dim Printing As New F00REPORT
            Printing.crvReport.ReportSource = vpReportDocument ' Set the Crystal Report -> Report Source
            Printing.ShowDialog() ' Print report in Crystal Report Viewer
            vpReportDocument.Close()

            Print_m02Payable = True
        Catch ex As Exception
            MsgBox("<z00Print.Print_m02Payable> " & ex.Message)
            Print_m02Payable = False
        End Try
    End Function

    Public Function Print_m02Payv(ByVal pVoucherNumber As String) As Boolean
        Try

            Dim vDs02Payv As New DataSet, vDs02PayvDist As New DataSet
            Dim strStatus As String, vDsDistStr As String, vVoucherNumber As String
            Dim vHaveDist As Boolean, strReport As String
            Print_m02Payv = False


            vDs02Payv = cls00Connection.getDataSet("SELECT * FROM m02Payv WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' ", vpConnStr)
            If vDs02Payv.Tables(0).Rows.Count <= 0 Then Exit Function
            vVoucherNumber = pVoucherNumber

            vDsDistStr = "SELECT * FROM m02PayvDet WHERE VoucherNumber = '" & vVoucherNumber & "'"
            vDs02PayvDist = cls00Connection.getDataSet(vDsDistStr, vpConnStr)
            vHaveDist = vDs02PayvDist.Tables(0).Rows.Count > 0

            If vHaveDist Then
                strReport = "\02PAYV00.RPT"
            Else
                strReport = "\02PAYV001.RPT"
            End If

            Call cls00Common.Report_Init(vpReportDocument, strReport)

            vpReportDocument.SetParameterValue("pVoucherNumber", vVoucherNumber)
            vpReportDocument.SetParameterValue("pGstRegNos", vppGstRegNos)
            vpReportDocument.SetParameterValue("pCompanyRoc", vppCompanyRoc)
            strStatus = ""

            If cls00Regional.Nothing_toString(vDs02Payv.Tables(0).Rows(0)!PostStatus) = "V" Then
                strStatus = "V O I D !"
            Else
                If (Val(cls00Regional.Nothing_toString(vDs02Payv.Tables(0).Rows(0)!BaseAmount)) <> Val(cls00Regional.Nothing_toString(vDs02Payv.Tables(0).Rows(0)!AppliedBase))) Then strStatus = "O U T  O F  B A L A N C E !"
            End If
            vpReportDocument.SetParameterValue("pStatus", strStatus)
            vpReportDocument.SetParameterValue("pCurrBase", vppCurrBase)

            'Select Case vppRptPayvSize
            '    Case "A5" : crxReport.PaperSize = crPaperA5 : crxReport.PaperOrientation = crLandscape
            '    Case "A4" : crxReport.PaperSize = crPaperA4 : crxReport.PaperOrientation = crPortrait
            '    Case Else : crxReport.PaperSize = crPaperUser : crxReport.PaperOrientation = crDefaultPaperOrientation
            'End Select

            Dim Printing As New F00REPORT
            Printing.crvReport.ReportSource = vpReportDocument ' Set the Crystal Report -> Report Source
            Printing.ShowDialog() ' Print report in Crystal Report Viewer
            vpReportDocument.Close()


            Print_m02Payv = True
        Catch ex As Exception
            MsgBox("<z00Print.Print_m02Payv> " & ex.Message)
            Print_m02Payv = False
        End Try
    End Function

    Public Function Print_m02Sales_SubComp(ByVal pVoucherNumber As String, ByVal pSubComp As String) As Boolean
        Try
            Dim vDs02Sales As New DataSet, vVoucherNumber As String = pVoucherNumber, strStatus As String
            Dim strReport As String
            Print_m02Sales_SubComp = False


            vDs02Sales = cls00Connection.getDataSet("SELECT * FROM m02Sales WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' ", vpConnStrComp)
            If vDs02Sales.Tables(0).Rows.Count <= 0 Then Exit Function
            If vpSec0207ViewPrice = False Then Exit Function

            strReport = "\02AR00.RPT"
            If cls00Regional.Nothing_toString(vDs02Sales.Tables(0).Rows(0)!PostStatus) = "D" Then strReport = "\02DO.RPT"
            If cls00Regional.Nothing_toString(vDs02Sales.Tables(0).Rows(0)!DocType) = "ARSJ" Then strReport = "\02ARSJ00.RPT"

            If Not vDs02Sales.Tables(0).Rows.Count <= 0 Then
                Call cls00Common.Report_Init_SubCompany(vpReportDocument, strReport, pSubComp)
                vVoucherNumber = cls00Regional.Nothing_toString(vDs02Sales.Tables(0).Rows(0)!VoucherNumber)

                strStatus = ""
                If cls00Regional.Nothing_toString(vDs02Sales.Tables(0).Rows(0)!PostStatus) = "V" Then
                    strStatus = "V O I D !"
                End If

                vpReportDocument.SetParameterValue("pVoucherNumber", vVoucherNumber)
                vpReportDocument.SetParameterValue("pStatus", strStatus)
                vpReportDocument.SetParameterValue("pDollars", Trim$(Val(cls00Regional.Nothing_toString(vDs02Sales.Tables(0).Rows(0)!AppliedOriginal))))

                'If pPrintOut = True Then
                '    crxReport.PrintOut(False)
                'Else
                '    Load(F00REPORT)
                '    F00REPORT.Show(1)
                'End If

                Dim Printing As New F00REPORT
                Printing.crvReport.ReportSource = vpReportDocument ' Set the Crystal Report -> Report Source
                If Mid(vppDocViewPrtARIN, 1, 1) = "Y" Then
                    Printing.crvReport.ShowPrintButton = True
                    Printing.crvReport.ShowExportButton = True
                Else
                    Printing.crvReport.ShowPrintButton = False
                    Printing.crvReport.ShowExportButton = False
                End If
                Printing.ShowDialog() ' Print report in Crystal Report Viewer
                vpReportDocument.Close()

                Print_m02Sales_SubComp = True
            End If
        Catch ex As Exception
            MsgBox("<z00Print.Print_m02Sales_SubComp> " & ex.Message)
            Print_m02Sales_SubComp = False
        End Try
    End Function

    Public Function Print_m02Sales(ByVal pVoucherNumber As String, Optional ByVal pPrintOut As Boolean = False) As Boolean
        Try
            Dim vDs02Sales As New DataSet, vVoucherNumber As String = pVoucherNumber, strStatus As String
            Dim strReport As String
            Print_m02Sales = False


            vDs02Sales = cls00Connection.getDataSet("SELECT * FROM m02Sales WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' ", vpConnStr)
            If vDs02Sales.Tables(0).Rows.Count <= 0 Then Exit Function
            If vpSec0207ViewPrice = False Then Exit Function

            strReport = "\02AR00.RPT"
            If cls00Regional.Nothing_toString(vDs02Sales.Tables(0).Rows(0)!PostStatus) = "D" Then strReport = "\02DO.RPT"
            If cls00Regional.Nothing_toString(vDs02Sales.Tables(0).Rows(0)!DocType) = "ARSJ" Then strReport = "\02ARSJ00.RPT"

            If Not vDs02Sales.Tables(0).Rows.Count <= 0 Then
                Call cls00Common.Report_Init(vpReportDocument, strReport)
                vVoucherNumber = cls00Regional.Nothing_toString(vDs02Sales.Tables(0).Rows(0)!VoucherNumber)

                strStatus = ""
                If cls00Regional.Nothing_toString(vDs02Sales.Tables(0).Rows(0)!PostStatus) = "V" Then
                    strStatus = "V O I D !"
                End If

                vpReportDocument.SetParameterValue("pVoucherNumber", vVoucherNumber)
                vpReportDocument.SetParameterValue("pStatus", strStatus)
                vpReportDocument.SetParameterValue("pGstRegNos", vppGstRegNos)
                vpReportDocument.SetParameterValue("pCompanyRoc", vppCompanyRoc)
                vpReportDocument.SetParameterValue("pDollars", Trim$(Val(cls00Regional.Nothing_toString(vDs02Sales.Tables(0).Rows(0)!AppliedOriginal))))

                'If pPrintOut = True Then
                '    crxReport.PrintOut(False)
                'Else
                '    Load(F00REPORT)
                '    F00REPORT.Show(1)
                'End If

                Dim Printing As New F00REPORT
                Printing.crvReport.ReportSource = vpReportDocument ' Set the Crystal Report -> Report Source
                If Mid(vppDocViewPrtARIN, 1, 1) = "Y" Then
                    Printing.crvReport.ShowPrintButton = True
                    Printing.crvReport.ShowExportButton = True
                Else
                    Printing.crvReport.ShowPrintButton = False
                    Printing.crvReport.ShowExportButton = False
                End If
                Printing.ShowDialog() ' Print report in Crystal Report Viewer
                vpReportDocument.Close()

                Print_m02Sales = True
            End If
        Catch ex As Exception
            MsgBox("<z00Print.Print_m02Sales> " & ex.Message)
            Print_m02Sales = False
        End Try
    End Function

    Public Function Print_m02PO(ByVal pPoNumber As String, Optional ByVal pPrintOut As Boolean = False) As Boolean

        Try
            Dim vDs02PO As New DataSet, vPoNumber As String = pPoNumber, strStatus As String
            Dim strReport As String
            Print_m02PO = False


            vDs02PO = cls00Connection.getDataSet("SELECT * FROM m02PO WHERE PoNumber = '" & cls00Regional.String_Filter(pPoNumber) & "' ", vpConnStr)
            If vDs02PO.Tables(0).Rows.Count <= 0 Then Exit Function

            strReport = "\02PUR00.RPT"

            If Not vDs02PO.Tables(0).Rows.Count <= 0 Then
                Call cls00Common.Report_Init(vpReportDocument, strReport)
                vPoNumber = cls00Regional.Nothing_toString(vDs02PO.Tables(0).Rows(0)!PoNumber)

                strStatus = ""
                If cls00Regional.Nothing_toString(vDs02PO.Tables(0).Rows(0)!PostStatus) = "V" Then
                    strStatus = "V O I D !"
                End If
                vpReportDocument.SetParameterValue("pStatus", strStatus)
                vpReportDocument.SetParameterValue("pPoNumber", vPoNumber)
                vpReportDocument.SetParameterValue("pGstRegNos", vppGstRegNos)
                vpReportDocument.SetParameterValue("pCompanyRoc", vppCompanyRoc)

                Dim Printing As New F00REPORT
                Printing.crvReport.ReportSource = vpReportDocument ' Set the Crystal Report -> Report Source
                Printing.ShowDialog() ' Print report in Crystal Report Viewer
                vpReportDocument.Close()

                Print_m02PO = True
            End If
        Catch ex As Exception
            MsgBox("<z00Print.Print_m02PO> " & ex.Message)
            Print_m02PO = False
        End Try
    End Function

    Public Function Print_m02SO(ByVal pSONumber As String, Optional ByVal pPrintOut As Boolean = False) As Boolean
        Print_m02SO = False
        Try
            Dim strReport As String
            Dim vDs02SO As New DataSet, vPoNumber As String = pSONumber

            vDs02SO = cls00Connection.getDataSet("SELECT * FROM m02SO WHERE SONumber='" & pSONumber & "' ")
            If RowCount(vDs02SO) <= 0 Then Exit Function

            Dim vSoNumber As String
            Dim vStatus As String
            strReport = "\02SO00.RPT"

            Call cls00Common.Report_Init(vpReportDocument, strReport)

            vSoNumber = GetDsValue(vDs02SO, "SoNumber")
            vpReportDocument.SetParameterValue("pSoNumber", vSoNumber)
            vpReportDocument.SetParameterValue("pCompanyRoc", vppCompanyRoc)
            vpReportDocument.SetParameterValue("pGstRegNos", vppGstRegNos)

            vStatus = ""
            If GetDsValue(vDs02SO, "PostStatus") = "V" Then
                vStatus = "V O I D !"
            End If
            vpReportDocument.SetParameterValue("pStatus", vStatus)

            If vppPaperSizeSo <> "" Then
                Dim oPS As New Drawing.Printing.PrinterSettings
                Dim docToPrint As New Drawing.Printing.PrintDocument
                docToPrint.PrinterSettings.PrinterName = oPS.PrinterName
                For i = 0 To docToPrint.PrinterSettings.PaperSizes.Count - 1
                    If docToPrint.PrinterSettings.PaperSizes(i).PaperName.ToUpper = vppPaperSizeSo.ToUpper Then
                        'rawKind = CInt(docToPrint.PrinterSettings.PaperSizes(i).GetType().GetField("kind", Reflection.BindingFlags.Instance Or Reflection.BindingFlags.NonPublic).GetValue(docToPrint.PrinterSettings.PaperSizes(i)))
                        'vpReportDocument.PrintOptions.PaperSize = CType(rawKind, CrystalDecisions.Shared.PaperSize)
                        vpReportDocument.PrintOptions.PaperSize = docToPrint.PrinterSettings.PaperSizes(i).RawKind
                        Exit For
                    End If
                Next
            End If

            If vppPrinterNameSo <> "" Then
                Dim printer As String = cls00Print.GetPrinter(vppPrinterNameSo)
                If printer = "" Then
                    MessageBox.Show("Error Printer Setting ")
                    Exit Function
                End If
                vpReportDocument.PrintOptions.PrinterName = printer
            End If

            If Not vppSoPrintPreview Then
                vpReportDocument.PrintToPrinter(1, False, 0, 0)
                MsgBox("Print Successful")
            Else

                If vppPrinterNameSo <> "" Or vppPaperSizeSo <> "" Then
                    Dim printer As String = cls00Print.GetPrinter(vppPrinterNameSo)
                    If printer = "" Then
                        MessageBox.Show("Error Printer Setting ")
                        Exit Function
                    End If
                    vpReportDocument.PrintOptions.PrinterName = printer

                    Dim F00REPORT As New F00REPORT
                    F00REPORT.crvReport.ReportSource = vpReportDocument ' Set the Crystal Report -> Report Source
                    '''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
                    For Each control As Control In F00REPORT.crvReport.Controls
                        If TypeOf control Is System.Windows.Forms.ToolStrip Then
                            'Dim tsItem As ToolStripItem = DirectCast(control, ToolStrip).Items(1)
                            Dim tsNewItem As ToolStripItem = DirectCast(control, ToolStrip).Items.Add("")
                            tsNewItem.ToolTipText = "Print"
                            Dim img As Image = My.Resources.printer_32
                            tsNewItem.Image = img
                            DirectCast(control, ToolStrip).Items.Insert(1, tsNewItem)
                            AddHandler tsNewItem.Click, AddressOf tsNewItem_Click
                        End If
                    Next

                    F00REPORT.crvReport.ShowPrintButton = False
                    ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
                    F00REPORT.ShowDialog() ' Print report in Crystal Report Viewer
                Else

                    Dim Printing As New F00REPORT
                    Printing.crvReport.ReportSource = vpReportDocument ' Set the Crystal Report -> Report Source
                    Printing.ShowDialog() ' Print report in Crystal Report Viewer
                    vpReportDocument.Close()
                End If
            End If

            Print_m02SO = True
        Catch ex As Exception
            MsgBox("<z00Print.Print_m02SO> " & ex.Message)
        End Try
    End Function

    Public Function Print_m14Grn(ByVal pGrNote As String, Optional ByVal pPrintOut As Boolean = False) As Boolean
        Try
            Dim vDs14GRN As New DataSet, vGrNote As String = pGrNote
            Dim strReport As String
            Print_m14Grn = False

            vDs14GRN = cls00Connection.getDataSet("SELECT * FROM m14Grn WHERE GRNOTE = '" & cls00Regional.String_Filter(pGrNote) & "' ", vpConnStr)
            If vDs14GRN.Tables(0).Rows.Count <= 0 Then Exit Function

            strReport = "\14GRN00.RPT"

            If Not vDs14GRN.Tables(0).Rows.Count <= 0 Then
                Call cls00Common.Report_Init(vpReportDocument, strReport)
                vGrNote = cls00Regional.Nothing_toString(vDs14GRN.Tables(0).Rows(0)!GRNOTE)

                vpReportDocument.SetParameterValue("pGrNote", vGrNote)
                'vpReportDocument.SetParameterValue("pGstRegNos", vppGstRegNos)
                'vpReportDocument.SetParameterValue("pCompanyRoc", vppCompanyRoc)

                Dim Printing As New F00REPORT
                Printing.crvReport.ReportSource = vpReportDocument ' Set the Crystal Report -> Report Source
                Printing.ShowDialog() ' Print report in Crystal Report Viewer
                vpReportDocument.Close()

                Print_m14Grn = True
            End If
        Catch ex As Exception
            MsgBox("<z00Print.Print_m14Grn> " & ex.Message)
            Print_m14Grn = False
        End Try
    End Function

    Public Sub Print_m14GTN(ByVal pGTNote As String)
        Try
            Dim strReport As String
            Dim vDs14GTN As New DataSet

            vDs14GTN = cls00Connection.getDataSet("SELECT * FROM m14GTN WHERE GTNote = '" & cls00Regional.String_Filter(pGTNote) & "' ")

            If RowCount(vDs14GTN) <= 0 Then Exit Sub

            strReport = "\14GTN00.RPT"

            If cls00Common.Report_Init(vpReportDocument, strReport) = False Then
                MsgBox("Failed To Load Report!", vbCritical)
                Exit Sub
            End If

            vpReportDocument.SetParameterValue("pGTNote", GetDsValue(vDs14GTN, "GTNote"))

            Dim Printing As New F00REPORT
            Printing.crvReport.ReportSource = vpReportDocument ' Set the Crystal Report -> Report Source
            Printing.ShowDialog() ' Print report in Crystal Report Viewer
            vpReportDocument.Close()
        Catch ex As Exception
            MsgBox("<z00Print.Print_m14GTN> " & ex.Message)
        End Try
    End Sub

    Public Function Print_m02PosSales(ByVal pSalesNo As String, ByVal vComputerName As String) As Boolean
        Print_m02PosSales = False
        Try
            Dim strReport As String
            Dim vRs02PosSales As New DataSet
            Dim LSduplicateCopy As String

            vRs02PosSales = cls00Connection.getDataSet("SELECT * FROM m02PosSales WHERE SalesNo = '" & cls00Regional.String_Filter(pSalesNo) & "' ")
            If RowCount(vRs02PosSales) <= 0 Then Exit Function

            LSduplicateCopy = "REPRINT COPY"

            strReport = "\18POSRecv.RPT"
            Call cls00Common.Report_Init(vpReportDocument, strReport)


            vpReportDocument.SetParameterValue("R1", GetGstIncluYN(vComputerName))
            vpReportDocument.SetParameterValue("R2", "")
            vpReportDocument.SetParameterValue("R3", "")

            vpReportDocument.SetParameterValue("R4", "")
            vpReportDocument.SetParameterValue("R5", "")
            vpReportDocument.SetParameterValue("R6", "")
            vpReportDocument.SetParameterValue("R7", "")
            vpReportDocument.SetParameterValue("R8", "")
            vpReportDocument.SetParameterValue("R9", "")
            vpReportDocument.SetParameterValue("R10", "")
            vpReportDocument.SetParameterValue("R11", "")
            vpReportDocument.SetParameterValue("R12", "")

            vpReportDocument.SetParameterValue("R13", "")
            vpReportDocument.SetParameterValue("R14", "")
            vpReportDocument.SetParameterValue("R15", "")
            vpReportDocument.SetParameterValue("R16", "")
            vpReportDocument.SetParameterValue("R17", "")
            vpReportDocument.SetParameterValue("R18", "")
            vpReportDocument.SetParameterValue("R19", "")
            vpReportDocument.SetParameterValue("R20", "")
            vpReportDocument.SetParameterValue("pSalesNo", pSalesNo)

            vpReportDocument.SetParameterValue("pReceiptType", "")
            vpReportDocument.SetParameterValue("pKitDetailYN", "")
            vpReportDocument.SetParameterValue("pQuantity", cls19POS.m02POSSalesDet_StockQuantity(pSalesNo))
            vpReportDocument.SetParameterValue("pAppliedValue", cls19POS.m02POSSalesDet_Value(pSalesNo))
            vpReportDocument.SetParameterValue("pTax1Desc", vppZposTax1Desc)
            vpReportDocument.SetParameterValue("pTax2Desc", vppZposTax2Desc)
            vpReportDocument.SetParameterValue("pDuplicateCopy", LSduplicateCopy)

            Dim Printing As New F00REPORT
            Printing.crvReport.ReportSource = vpReportDocument ' Set the Crystal Report -> Report Source
            Printing.ShowDialog() ' Print report in Crystal Report Viewer
            vpReportDocument.Close()

            Print_m02PosSales = True
        Catch ex As Exception
            MsgBox("<z00Print.Print_m02PosSales> " & ex.Message)
        End Try
    End Function

    Private Function GetGstIncluYN(ByVal vpComputerName As String) As String
        Dim LSsql As String
        Dim LRpos As New DataSet
        Dim LRlocation As New DataSet
        Dim LSlocation As String

        LSsql = "SELECT * FROM m18POS WHERE Computer = '" & cls00Regional.String_Filter(vpComputerName) & "' "

        LRpos = cls00Connection.getDataSet(LSsql)

        If RowCount(LRpos) <= 0 Then
            GetGstIncluYN = ""
        Else
            LSlocation = GetDsValue(LRpos, "Location1")

            LSsql = "SELECT * FROM m14Location where Location = '" & cls00Regional.String_Filter(LSlocation) & "'"
            LRlocation = cls00Connection.getDataSet(LSsql)
            If RowCount(LRlocation) Then
                GetGstIncluYN = ""          ' 2
            Else                            ' 3
                GetGstIncluYN = GetDsValue(LRlocation, "GstIncluYN")
            End If
            LRlocation.Clear()
            LRlocation.Dispose()
        End If
        LRpos.Clear()
        LRpos.Dispose()
    End Function

    Public Function GetPrinter(ByVal printer As String) As String
        GetPrinter = ""
        Dim printerRealName As String = ""
        printer = printer.ToLower
        For i = 0 To Printers.Count - 1
            'If printer = Printers.Item(i).DeviceName Then
            If Printers.Item(i).DeviceName.ToLower.StartsWith(printer) Then
                printerRealName = Printers.Item(i).DeviceName
                GetPrinter = printerRealName
                Exit Function
            End If
        Next
    End Function

    Public Function PrintPDFFile(ByVal pdfPath As String, ByVal printSettings As System.Drawing.Printing.PrinterSettings) As Boolean
        PrintPDFFile = False
        Using doc = PdfiumViewer.PdfDocument.Load(pdfPath)
            If doc IsNot Nothing Then
                Using document = doc.CreatePrintDocument(PdfiumViewer.PdfPrintMode.CutMargin)
                    document.PrinterSettings = printSettings
                    document.PrintController = New System.Drawing.Printing.StandardPrintController
                    document.Print()
                    PrintPDFFile = True
                End Using
            End If
        End Using
    End Function
End Class
