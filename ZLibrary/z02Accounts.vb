Option Explicit On

Imports System.Data.SqlClient
Imports ZLibrary

Public Class z02Accounts
#Region "REFERENCE MONITOR"
    Function RefMon_Exist(ByVal vRefType As String) As Boolean
        RefMon_Exist = False
        Dim vDs02RefMonSel As New DataSet

        Try
            vDs02RefMonSel = cls00Connection.getDataSet("SELECT *, m02RefMonitor.Gst AS Gst, m02RefMonitor.GstRate AS GstRate " &
            "FROM m02RefMonitor LEFT OUTER JOIN " &
                    "m02ChartOfAccounts ON " &
                    "m02RefMonitor.LedgerCode = m02ChartOfAccounts.LedgerCode " &
                    "AND m02RefMonitor.SubLedgerCode = m02ChartOfAccounts.SubLedgerCode " &
            "WHERE RefType = '" & cls00Regional.String_Filter(vRefType) & "'", vpConnStr)

            If vDs02RefMonSel.Tables(0).Rows.Count <= 0 Then
                RefMon_Exist = False
            Else
                RefMon_Exist = True
            End If

            vDs02RefMonSel.Clear()
            vDs02RefMonSel.Dispose()
        Catch ex As Exception
            MsgBox("<z02Accounts.RefMon_Exist> " & ex.Message)
        End Try
    End Function
#End Region

#Region "SUB CODE"
    Function SubCode_Exist(ByVal vModule As String, ByVal vSubCode As String) As Boolean
        Dim retval As Object
        Dim obj

        retval = SubCode_Array(vModule)

        For Each obj In retval
            If vSubCode = Left(obj, 4) Then
                SubCode_Exist = True
                Exit Function
            End If
        Next

        SubCode_Exist = False
    End Function

    Function SubCode_Array(ByVal pModule As String) As Object
        Return SubCode_Array(pModule, False)
    End Function

    Function SubCode_Array(ByVal pModule As String, ByVal pIsGroupAuthoritySetup As Boolean) As Object
        Dim x() As String
        Dim intSize As Integer = 0

        ReDim Preserve x(intSize) ' Initialize the array if not it will result a null reference when no value is assigned

        Select Case pModule
            '-----------------
            ' Journal
            '-----------------
            Case "JRNV"
                intSize = 3
                ReDim x(intSize)
                x(0) = "DIST - DISTRIBUTION"
                x(1) = "ARIN - ACCOUNT RECEIVABLE"
                x(2) = "APIN - ACCOUNT PAYABLE"
                'CONT
                If vpMod0307 Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "CONTRA - MODULE MONITOR"
                    intSize = intSize + 1
                End If

                ' Project
                If vpMod1201 = True Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "PROJ - PROJECT"
                    intSize = intSize + 1
                End If

                ' Payable or Sales
                If vpMod0204 = True Or vpMod0207 = True Then
                    ReDim Preserve x(intSize + 2)
                    x(intSize) = "ARLD - DEBTOR LEDGER"
                    x(intSize + 1) = "APLD - CREDITOR LEDGER"
                    intSize = intSize + 2
                End If

                If vpMod2135 = True Then
                    ReDim Preserve x(intSize + 2)
                    x(intSize) = "PPMT - PREPAYMENT"
                    x(intSize + 1) = "PPMS - PREPAYMENT SETTLEMENT"
                    intSize = intSize + 2
                End If

                If vpMod0263 Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "DEPO - DEPOSIT"

                    intSize = intSize + 1
                End If

                If vpMod2137 Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "DPCT - Depreciation"

                    intSize = intSize + 1
                End If

                If vpMod2101 = True Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "RIPC - RENTAL ITEM PURCHASE COST"
                    intSize = intSize + 1
                End If
                If vpMod0901 Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "ASDP - ASSET DEPRECIATION"
                    intSize = intSize + 1
                End If
            '-----------------
            ' Receipt Voucher
            '-----------------
            Case "RECV"
                intSize = 2
                ReDim x(intSize)
                x(1) = "DIST - DISTRIBUTION"
                If vpMod0207 = True Then
                    x(0) = "ARIN - ACCOUNT RECEIVABLE"
                End If

                If vpMod0204 Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "APCN - CREDIT NOTE"
                    intSize = intSize + 1
                End If

                If vpMod0504 = True Then
                    ReDim Preserve x(intSize + 3)
                    x(intSize) = "MIIN - MOTOR INSURANCE"
                    intSize += +1
                    x(intSize) = "MIPR - MOTOR PRINCIPAL"
                    intSize += +1
                    x(intSize) = "MISL - MOTOR INSURANCE SALESMAN COMMISSION"
                    intSize += +1
                End If
                If vpMod0503 = True Then
                    If vppIsHideVEPUVESL Then
                        ReDim Preserve x(intSize + 3)
                    Else
                        ReDim Preserve x(intSize + 5)
                        x(intSize) = "VEPU - VEHICLE PURCHASE"
                        intSize += +1
                        x(intSize) = "VESL - VEHICLE SALES"
                        intSize += +1
                    End If
                    x(intSize) = "VEST - VEHICLE STOCK COSTING"
                    intSize += +1
                    x(intSize) = "VEIS - VEHICLE SALES INVOICE"
                    intSize += +1
                    x(intSize) = "VECM - VEHICLE COMMISSION"
                    intSize += +1
                End If

                If vpMod0527 = True Then
                    ReDim Preserve x(intSize + 2)
                    x(intSize) = "FLIN - FLOOR STOCK WITH FINANCE"
                    intSize += +1
                    x(intSize) = "FLOT - FLOOR STOCK WITH BORROWER"
                    intSize += +1
                End If

                If vpMod0528 = True Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "LUMS - LETTER OF UNDERTAKING"
                    intSize += +1
                End If

                If vpMod0526 = True Then
                    ReDim Preserve x(intSize + 3)
                    x(intSize) = "AGFN - HP AGENCY FINANCE"
                    intSize += +1
                    x(intSize) = "AGDL - HP AGENCY DEALER"
                    intSize += +1
                    x(intSize) = "AGSL - HP AGENCY SALESMAN"
                    intSize += +1
                End If

                If vpMod3501 = True Then
                    ReDim Preserve x(intSize + 6)
                    x(intSize) = "ABBP - AUTO BIDDING BIDDER PENALTY"
                    intSize += +1
                    x(intSize) = "ABCC - AUTO BID CONTRACT COMPLETION"
                    intSize += +1
                    x(intSize) = "ABCF - AUTO BID CONSIGNMENT FEE"
                    intSize += +1
                    x(intSize) = "ABMF - AUTO BID MEMBER FEE"
                    intSize += +1
                    x(intSize) = "ABNF - AUTO BIDDING NEGOTIATION FEE"
                    intSize += +1
                    x(intSize) = "ABSD - AUTO BID MEMBER SECURITY DEPOSIT"
                    intSize += +1
                End If

                If vpMod0502 = True Then
                    ReDim Preserve x(intSize + 5)
                    x(intSize) = "HPCS - HIRE PURCHASE COST"
                    intSize += +1
                    If GSHPMSAccrualBasic = False Then
                        x(intSize) = "HPLN - HP LOAN DISBURSEMENT"
                        intSize += +1
                    End If

                    x(intSize) = "HPCM - HP LOAN COMMISSION"
                    intSize += +1
                    x(intSize) = "HPHI - HP INSTALMENT"
                    intSize += +1
                    x(intSize) = "HPHS - HP SETTLEMENT"
                    intSize += +1
                End If

                If vpMod0571 Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "VEFL - VEHICLE FLOOR"
                    intSize += +1
                End If

                If vpMod1826 = True Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "PVOU - POS Voucher"
                    intSize += +1
                End If

                intSize = intSize
                '    End If
                ' LAW
                If vpMod0801 = True Then
                    ReDim Preserve x(intSize + 2)
                    x(intSize) = "LWCL - CLIENT ACCOUNT"
                    x(intSize + 1) = "LWCS - DISBURSEMENT"
                    intSize = intSize + 2
                End If

                ' ZSTATS
                If vpMod2501 = True Then
                    ReDim Preserve x(intSize + 2)
                    x(intSize) = "STCL - CLIENT ACCOUNT"
                    x(intSize + 1) = "STCS - DISBURSEMENT"
                    intSize = intSize + 2
                End If

                ' RENTAL
                If vpMod2101 = True Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "RICS - RENTAL ITEM COST TYPE"
                    intSize = intSize + 1
                End If
                If vpMod2127 Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "RMTF - RENTAL MEMBER TRANSACTION"
                    intSize = intSize + 1
                End If
                If vpMod0505 Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "BDLN - BLOCK DISCOUNT DISBURSEMENT"
                    intSize = intSize + 3
                End If
                'MONEY LENDING
                If vpMod0534 Then
                    ReDim Preserve x(intSize + 2)
                    x(intSize) = "MLIN - ML INSTALMENT"
                    x(intSize + 1) = "MLSE - ML SETTLEMENT"
                    intSize = intSize + 2
                End If

                'CONT
                If vpMod0307 Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "CONTRA - MODULE MONITOR"
                    intSize = intSize + 1
                End If

                'BD
                If vpMod0545 Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "BDAV - BLOCK DISCOUNT ADVANCE PAYMENT"
                    intSize = intSize + 1
                End If

                If vpMod1801 And vpMod1815 And IIf(pIsGroupAuthoritySetup = True, True, vpSec1815) Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "PMTF - MEMBER TRANSACTION"
                    intSize = intSize + 1
                End If

                If vpMod0263 Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "DEPO - DEPOSIT"
                    intSize = intSize + 1

                    If vppShowDepositOnStatement Then
                        x(intSize) = "DEPU - DEPOSIT USED"
                        intSize = intSize + 1
                    End If
                End If

                If vpMod2135 = True Then
                    ReDim Preserve x(intSize + 1)

                    x(intSize) = "PPMS - PREPAYMENT SETTLEMENT"
                    intSize = intSize + 1
                End If
            '-----------------
            ' Sales / Billing
            '-----------------
            Case "ARIN"
                Try
                    intSize = 1
                    ReDim x(intSize)
                    x(0) = "DIST - DISTRIBUTION"

                    ' ZWHEELS
                    If vpMod0503 = True Then
                        ReDim Preserve x(intSize + 5)
                        x(intSize) = "VESL - VEHICLE SALES"
                        x(intSize + 1) = "VEIS - VEHICLE SALES INVOICE"
                        x(intSize + 2) = "VEPU - VEHICLE PURCHASE"
                        x(intSize + 3) = "VEST - VEHICLE STOCK COSTING"
                        x(intSize + 4) = "VECM - VEHICLE COMMISSION"
                        intSize = intSize + 5
                    End If
                    If vpMod0527 Then
                        ReDim Preserve x(intSize + 2)
                        x(intSize) = "FLIN - FLOOR STOCK WITH FINANCE"
                        x(intSize + 1) = "FLOT - FLOOR STOCK WITH BORROWER"
                        intSize = intSize + 2
                    End If

                    If vpMod0504 = True Then
                        ReDim Preserve x(intSize + 1)
                        x(intSize) = "MIIN - MOTOR INSURANCE"
                        intSize = intSize + 1
                    End If

                    ' LAW
                    If vpMod0801 = True Then
                        ReDim Preserve x(intSize + 2)
                        x(intSize) = "LWCS - DISBURSEMENT"
                        x(intSize + 1) = "LWPF - PROFESSION FEE"
                        intSize = intSize + 2
                    End If

                    ' PROJECT
                    If vpMod1201 = True Then
                        ReDim Preserve x(intSize + 1)
                        x(intSize) = "PROJ - PROJECT"
                        intSize = intSize + 1
                    End If

                    ' STOCK
                    If vpMod1401 = True Then
                        ReDim Preserve x(intSize + 1)
                        x(intSize) = "STCK - STOCK INVENTORY"
                        intSize = intSize + 1
                    End If

                    If vpMod1601 = True Then
                        ReDim Preserve x(intSize + 1)
                        x(intSize) = "JOBN - JOB NO"
                        intSize = intSize + 1
                    End If

                    ' Work shop
                    If vpMod1901 = True Then
                        ReDim Preserve x(intSize + 1)
                        x(intSize) = "LABR - LABOUR"
                        intSize = intSize + 1
                    End If

                    ' Hire Agreement
                    If vpMod2101 = True Then
                        ReDim Preserve x(intSize + 1)
                        x(intSize) = "HIRE - HIRE AGREEMENT"
                        x(intSize + 1) = "HIAV - HIRE AGREEMENT ADVANCE"
                        intSize = intSize + 2
                    End If

                    ' LAW
                    If vpMod2501 = True Then
                        ReDim Preserve x(intSize + 2)
                        x(intSize) = "STCS - DISBURSEMENT"
                        x(intSize + 1) = "STPF - PROFESSION FEE"
                        intSize = intSize + 2
                    End If

                    'Asset
                    If vpMod0902 = True Then
                        ReDim Preserve x(intSize + 1)
                        x(intSize) = "ASST - ASSET/EQUPMENT"
                        intSize = intSize + 1
                    End If

                    ' RENTAL
                    If vpMod2101 = True Then
                        ReDim Preserve x(intSize + 2)
                        x(intSize) = "RICS - RENTAL ITEM COST TYPE"
                        x(intSize + 1) = "RISV - RENTAL ITEM SCRAPPED VALUE"
                        intSize = intSize + 2
                    End If

                    'CONT
                    If vpMod0307 Then
                        ReDim Preserve x(intSize + 1)
                        x(intSize) = "CONTRA - MODULE MONITOR"
                        intSize = intSize + 1
                    End If

                    If vpMod2127 Then
                        ReDim Preserve x(intSize + 1)
                        x(intSize) = "RMTF - RENTAL MEMBER TRANSACTION"

                        intSize = intSize + 1
                    End If

                    If vpMod2413 Then
                        ReDim Preserve x(intSize + 1)
                        x(intSize) = "SERV - SERVICE RECORD"
                        intSize = intSize + 1
                    End If

                    If (vpMod0238 = True Or vpMod0264) And IIf(pIsGroupAuthoritySetup = True, True, vpSec0605AssignVendor) And IIf(pIsGroupAuthoritySetup = True, True, Not vppDisableSTIDOnInvoice) Then
                        ReDim Preserve x(intSize + 1)
                        x(intSize) = "STID - STOCK INDENT"
                        intSize = intSize + 1
                    End If

                    If vpMod0263 Then
                        ReDim Preserve x(intSize + 1)
                        x(intSize) = "DEPO - DEPOSIT"
                        intSize = intSize + 1

                        If vppShowDepositOnStatement Then
                            x(intSize) = "DEPU - DEPOSIT USED"
                            intSize = intSize + 1
                        End If
                    End If

                    If vpMod0267 Then
                        ReDim Preserve x(intSize + 1)
                        x(intSize) = "UTIL - UTILITY BILLING"
                        intSize = intSize + 1
                    End If
                    'If vpMod05122 Then
                    '    ReDim Preserve x(intSize + 1)
                    '    x(intSize) = "HPAP - HP APPLICATION"
                    '    intSize = intSize + 1
                    'End If
                    If vpMod0526 = True Then
                        ReDim Preserve x(intSize + 3)
                        x(intSize) = "AGFN - HP AGENCY FINANCE"
                        intSize += +1
                        x(intSize) = "AGDL - HP AGENCY DEALER"
                        intSize += +1
                        x(intSize) = "AGSL - HP AGENCY SALESMAN"
                        intSize += +1
                    End If

                    'If vpMod0502 = True Then
                    '    ReDim Preserve x(intSize + 1)
                    '    x(intSize) = "HPCM - HP LOAN COMMISSION"
                    '    intSize += +1
                    'End If

                Catch ex As Exception
                    MsgBox("<z02Accounts.SubCode_Array-'ARIN'> " & ex.Message)
                End Try

            '-----------------
            ' Payable
            '-----------------
            Case "APIN"
                intSize = 1
                ReDim x(intSize)
                x(0) = "DIST - DISTRIBUTION"

                ' ZWHEELS
                If vpMod0503 = True Then
                    ReDim Preserve x(intSize + 7)
                    x(intSize) = "VEPU - VEHICLE PURCHASE"
                    x(intSize + 1) = "VEST - VEHICLE STOCK COSTING"
                    x(intSize + 2) = "VEIP - VEHICLE PAYABLE INVOICE"
                    x(intSize + 3) = "VESL - VEHICLE SALES"
                    x(intSize + 5) = "VECM - VEHICLE COMMISSION"
                    x(intSize + 6) = "VEFL - VEHICLE FLOOR"
                    'GoTo EXITF
                    intSize = intSize + 7
                End If

                If vpMod0527 Then
                    ReDim Preserve x(intSize + 2)
                    x(intSize) = "FLOT - FLOOR STOCK WITH BORROWER"
                    x(intSize + 1) = "FLIN - FLOOR STOCK WITH FINANCE"
                    intSize = intSize + 2
                End If
                If vpMod0502 Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "HPCS - HIRE PURCHASE COST"
                    intSize = intSize + 1
                End If

                If vpMod0504 = True Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "MISL - MOTOR INSURANCE SALESMAN COMMISSION"
                    intSize += +1
                End If

                If vpMod0573 = True Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "VEPO - VEHICLE PURCHASE (AUTO GENERATE)"
                    'GoTo EXITF
                    intSize = intSize + 1
                End If

                If vpMod2101 = True Then
                    ReDim Preserve x(intSize + 2)
                    x(intSize) = "RICS - RENTAL ITEM COST TYPE"
                    x(intSize + 1) = "RIPC - RENTAL ITEM PURCHASE COST"
                    'GoTo EXITF
                    intSize = intSize + 2
                End If

                ' LAW
                If vpMod0801 = True Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "LWCS - DISBURSEMENT"
                    'GoTo EXITF
                    intSize = intSize + 1
                End If

                ' PROJECT
                If vpMod1201 = True Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "PROJ - PROJECT"
                    'GoTo EXITF
                    intSize = intSize + 1
                End If

                ' STOCK
                If vpMod1401 = True Then
                    ReDim Preserve x(intSize + 2)
                    x(intSize) = "GRNT - GOOD RECEIVE NOTE"
                    x(intSize + 1) = "STCK - STOCK INVENTORY"
                    intSize = intSize + 2
                End If
                'ZJOB
                If vpMod1601 = True Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "JOBN - JOB NO"
                    intSize = intSize + 1
                End If

                'Asset
                If vpMod0902 = True Then
                    ReDim Preserve x(intSize + 2)
                    x(intSize) = "ASST - ASSET/EQUPMENT"
                    x(intSize + 1) = "ASAC - ASSET ADDITIONAL COST"
                    intSize = intSize + 2
                End If

                'CONT
                If vpMod0307 Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "CONTRA - MODULE MONITOR"
                    intSize = intSize + 1
                End If

                If vpMod1902 And vpSec1901 Then
                    ReDim Preserve x(intSize + 2)
                    x(intSize) = "WOST - WORK ORDER STOCK"
                    intSize = intSize + 1

                    x(intSize) = "WOSC - WORK ORDER SUBCON"
                    intSize = intSize + 1
                End If


                If vpMod0263 Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "DEPO - DEPOSIT"

                    intSize = intSize + 1
                End If
                'If vpMod05122 Then
                '    ReDim Preserve x(intSize + 1)
                '    x(intSize) = "HPAP - HP APPLICATION"
                '    intSize = intSize + 1
                'End If
                If vpMod2135 = True Then
                    ReDim Preserve x(intSize + 2)

                    x(intSize) = "PPMS - PREPAYMENT SETTLEMENT"
                    intSize = intSize + 1

                    x(intSize) = "PPMT - PREPAYMENT"
                    intSize = intSize + 1

                End If
                If vpMod0526 = True Then
                    ReDim Preserve x(intSize + 3)
                    x(intSize) = "AGFN - HP AGENCY FINANCE"
                    intSize += +1
                    x(intSize) = "AGDL - HP AGENCY DEALER"
                    intSize += +1
                    x(intSize) = "AGSL - HP AGENCY SALESMAN"
                    intSize += +1
                End If
                'If vpMod0502 = True Then
                '    ReDim Preserve x(intSize + 1)
                '    x(intSize) = "HPCM - HP LOAN COMMISSION"
                '    intSize += +1
                'End If
            '-----------------
            ' Payment
            '-----------------
            Case "PAYV"
                intSize = 2
                ReDim x(intSize)

                x(1) = "DIST - DISTRIBUTION"
                If vpMod0204 = True Then
                    x(0) = "APIN - ACCOUNT PAYABLE"
                End If

                If vpMod0207 Then
                    ReDim Preserve x(intSize + 1)
                    x(2) = "ARCN - CREDIT NOTE"
                    intSize = intSize + 1
                End If

                If vpMod0504 = True Then
                    ReDim Preserve x(intSize + 4)
                    x(intSize) = "MIIN - MOTOR INSURANCE"
                    intSize += +1
                    x(intSize) = "MIPR - MOTOR PRINCIPAL"
                    intSize += +1
                    x(intSize) = "MISL - MOTOR INSURANCE SALESMAN COMMISSION"
                    intSize += +1

                    x(intSize) = "MIEX - MOTOR INSURANCE ADDITIONAL EXPENSES"
                    intSize += +1
                End If

                If vpMod0503 = True Then
                    If vppIsHideVEPUVESL Then
                        ReDim Preserve x(intSize + 3)
                    Else
                        ReDim Preserve x(intSize + 5)
                        x(intSize) = "VEPU - VEHICLE PURCHASE"
                        intSize += +1
                        x(intSize) = "VESL - VEHICLE SALES"
                        intSize += +1
                    End If
                    x(intSize) = "VECM - VEHICLE COMMISSION"
                    intSize += +1
                    x(intSize) = "VEST - VEHICLE STOCK COSTING"
                    intSize += +1
                    x(intSize) = "VEIP - VEHICLE PAYABLE INVOICE"
                    intSize += +1
                End If

                If vpMod0527 = True Then
                    ReDim Preserve x(intSize + 2)
                    x(intSize) = "FLIN - FLOOR STOCK WITH FINANCE"
                    intSize += +1
                    x(intSize) = "FLOT - FLOOR STOCK WITH BORROWER"
                    intSize += +1
                End If

                If vpMod0528 = True Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "LUMS - LETTER OF UNDERTAKING"
                    intSize += +1
                End If

                If vpMod0526 = True Then
                    ReDim Preserve x(intSize + 3)
                    x(intSize) = "AGFN - HP AGENCY FINANCE"
                    intSize += +1
                    x(intSize) = "AGDL - HP AGENCY DEALER"
                    intSize += +1
                    x(intSize) = "AGSL - HP AGENCY SALESMAN"
                    intSize += +1
                End If

                If vpMod05121 Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "HPOP - HP OVERPAID"
                    intSize += +1
                End If

                If vpMod3501 = True Then
                    ReDim Preserve x(intSize + 6)
                    x(intSize) = "ABBP - AUTO BIDDING BIDDER PENALTY"
                    intSize += +1
                    x(intSize) = "ABCC - AUTO BID CONTRACT COMPLETION"
                    intSize += +1
                    x(intSize) = "ABCF - AUTO BID CONSIGNMENT FEE"
                    intSize += +1
                    x(intSize) = "ABMF - AUTO BID MEMBER FEE"
                    intSize += +1
                    x(intSize) = "ABNF - AUTO BIDDING NEGOTIATION FEE"
                    intSize += +1
                    x(intSize) = "ABSD - AUTO BID MEMBER SECURITY DEPOSIT"
                    intSize += +1
                End If

                If vpMod0502 = True Then
                    ReDim Preserve x(intSize + 3)
                    x(intSize) = "HPCS - HIRE PURCHASE COST"
                    intSize += +1
                    If GSHPMSAccrualBasic = False Then
                        x(intSize) = "HPLN - HP LOAN DISBURSEMENT"
                        intSize += +1
                    End If
                    x(intSize) = "HPCM - HP LOAN COMMISSION"
                    intSize += +1
                End If

                If vpMod0571 Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "VEFL - VEHICLE FLOOR"
                    intSize += +1
                End If

                ' CONT
                If vpMod0307 Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "CONTRA - MODULE MONITOR"
                    intSize = intSize + 1
                End If

                ' LAW
                If vpMod0801 = True Then
                    ReDim Preserve x(intSize + 2)
                    x(intSize) = "LWCL - CLIENT ACCOUNT"
                    x(intSize + 1) = "LWCS - DISBURSEMENT"
                    intSize = intSize + 2
                End If

                ' PROJECT
                If vpMod1201 = True Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "PROJ - PROJECT"
                    intSize = intSize + 1
                End If

                ' JOB
                If vpMod1601 = True Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "JOBN - JOB NO"
                    intSize = intSize + 1
                End If

                ' ZSTATS
                If vpMod2501 = True Then
                    ReDim Preserve x(intSize + 2)
                    x(intSize) = "STCL - CLIENT ACCOUNT"
                    x(intSize + 1) = "STCS - DISBURSEMENT"
                    intSize = intSize + 2
                End If

                ' ZRENTAL
                If vpMod2101 = True Then
                    ReDim Preserve x(intSize + 2)
                    x(intSize) = "RICS - RENTAL ITEM COST TYPE"
                    x(intSize + 1) = "RIPC - RENTAL ITEM PURCHASE COST"
                    intSize = intSize + 2
                End If

                If vpMod2127 Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "RMTF - RENTAL MEMBER TRANSACTION"

                    intSize = intSize + 1
                End If

                'ZWHEEL BD
                If vpMod0505 Then
                    ReDim Preserve x(intSize + 3)
                    x(intSize) = "HPFI - BLOCK DISCOUNT INSTALMENT"
                    x(intSize + 1) = "HPFS - BLOCK DISCOUNT SETTLEMENT"
                    x(intSize + 2) = "BDLN - BLOCK DISCOUNT DISBURSEMENT"
                    intSize = intSize + 3
                End If

                If vpMod0502 = True Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "HPAV - HP ADVANCE PAYMENT"
                    intSize += +1
                End If

                If vpMod1718 Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "HRCL - STAFF CLAIM"

                    intSize = intSize + 1
                End If

                If vpMod0501 Then
                    If vpMod0503 And vpMod0593 Then
                        ReDim Preserve x(intSize + 1)
                        x(intSize) = "VCOE - COE BIDDING"

                        intSize = intSize + 1
                    End If
                End If
                If vpMod0263 Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "DEPO - DEPOSIT"

                    intSize = intSize + 1
                End If

                If vpMod2135 Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "PPMT - PREPAYMENT"

                    intSize = intSize + 1
                End If

                If vpMod1901 Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "WOBH - WORK ORDER ON BEHALF"

                    intSize = intSize + 1
                End If

                If vpMod1902 And vpSec1901 Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "WOST - WORK ORDER STOCK"
                    intSize = intSize + 1
                End If

            '-----------------
            ' Purchase Order
            '-----------------
            Case "PURO"
                intSize = 1
                ReDim x(intSize)
                x(0) = "DIST - DISTRIBUTION"

                ' PROJECT
                If vpMod1201 = True Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "PROJ - PROJECT"
                    intSize = intSize + 1
                End If

                ' STOCK
                If vpMod1401 = True Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "STCK - STOCK INVENTORY"
                    intSize = intSize + 1
                End If

                ' ZJOB
                If vpMod1601 = True Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "JOBN - JOB NO"
                    intSize = intSize + 1
                End If
                '[/jiancheng] 20131115 ST201311-046
                If vpMod1902 And IIf(pIsGroupAuthoritySetup = True, True, vpSec1901) Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "WOST - WORK ORDER STOCK"
                    intSize = intSize + 1
                End If
                '[jiancheng/] 20131115 ST201311-046

                If (vpMod0238 = True Or vpMod0264) And vpSec0605AssignVendor Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "STID - STOCK INDENT"
                    intSize = intSize + 1
                End If
            '-----------------
            ' Purchase Order
            '-----------------
            Case "SLSO"
                intSize = 1
                ReDim x(intSize)
                x(0) = "DIST - DISTRIBUTION"

                ' PROJECT
                If vpMod1201 = True Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "PROJ - PROJECT"
                    intSize = intSize + 1
                End If

                ' STOCK
                If vpMod1401 = True Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "STCK - STOCK INVENTORY"
                    intSize = intSize + 1
                End If

                If (vpMod0238 = True Or vpMod0264) And IIf(pIsGroupAuthoritySetup = True, True, vpSec0605AssignVendor) Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "STID - STOCK INDENT"
                    intSize = intSize + 1
                End If
            '-----------------
            ' Purchase Requisition
            '-----------------
            Case "PURE"
                intSize = 1
                ReDim x(intSize)
                x(0) = "DIST - DISTRIBUTION"

                ' PROJECT
                If vpMod1201 = True Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "PROJ - PROJECT"
                    intSize = intSize + 1
                End If

                ' STOCK
                If vpMod1401 = True Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "STCK - STOCK INVENTORY"
                    intSize = intSize + 1
                End If
            '-----------------
            ' Pack /Export
            '-----------------
            Case "PACK"
                intSize = 1
                ReDim x(intSize)
                x(0) = "DIST - DISTRIBUTION"

                ' STOCK
                If vpMod1401 = True Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "STCK - STOCK INVENTORY"
                    intSize = intSize + 1
                End If

                If (vpMod0238 = True Or vpMod0264) And IIf(pIsGroupAuthoritySetup = True, True, vpSec0605AssignVendor) Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "STID - STOCK INDENT"
                    intSize = intSize + 1
                End If

            '----------------------
            ' Goods Receive Note
            '----------------------
            Case "GRNT"
                intSize = 0
                ReDim x(intSize)

                ' PROJECT
                If vpMod1201 = True Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "PROJ - PROJECT"
                    intSize = intSize + 1
                End If

                ' STOCK
                If vpMod1401 = True Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "STCK - STOCK"
                    intSize = intSize + 1
                End If

            Case "BISH"
                intSize = 2
                ReDim x(intSize)
                x(0) = "DIST - DISTRIBUTION"
                x(1) = "RICS - RENTAL ITEM COST TYPE"

                If vpMod2136 = True Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "DEPO - DEPOSIT"
                    intSize = intSize + 1
                End If
            Case "JOBS"
                intSize = 1
                ReDim x(intSize)
                x(0) = "DIST - DISTRIBUTION"

                ' STOCK
                If vpMod1401 = True Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "STCK - STOCK INVENTORY"
                    intSize = intSize + 1
                End If

            '----------------------
            ' Quotation
            '----------------------
            Case "QUOT"
                intSize = 1
                ReDim x(intSize)
                x(0) = "DIST - DISTRIBUTION"

                ' STOCK
                If vpMod1401 = True Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "STCK - STOCK INVENTORY"
                    intSize = intSize + 1
                End If

                'STOCK INDENT
                If (vpMod0238 = True Or vpMod0264) And IIf(pIsGroupAuthoritySetup = True, True, vpSec0605AssignVendor) Then
                    ReDim Preserve x(intSize + 1)
                    x(intSize) = "STID - STOCK INDENT"
                    intSize = intSize + 1
                End If
        End Select
EXITF:
        Array.Sort(x)
        SubCode_Array = x
    End Function


#End Region
    'finish
    Sub Account_Close()
        Try
            Dim vDs02Coa As New DataSet
            vDs02Coa = cls00Connection.getDataSet("SELECT LEFT(m02Gl.sequence,2) AS Sequence1,m02ChartOfAccounts.code as COACode, * FROM m02ChartOfAccounts, m02Gl WHERE m02ChartOfAccounts.GlId = m02Gl.GlId", vpConnStr)

            For i = 0 To vDs02Coa.Tables(0).Rows.Count - 1
                Dim DblCurrentOpening As Double, DblCurrentPeriod01 As Double, DblCurrentPeriod02 As Double, DblCurrentPeriod03 As Double, DblCurrentPeriod04 As Double, DblCurrentPeriod05 As Double,
                    DblCurrentPeriod06 As Double, DblCurrentPeriod07 As Double, DblCurrentPeriod08 As Double, DblCurrentPeriod09 As Double, DblCurrentPeriod10 As Double,
                    DblCurrentPeriod11 As Double, DblCurrentPeriod12 As Double, DblCurrentPeriod13 As Double, DblCurrentPeriod14 As Double, DblCurrentPeriod15 As Double,
                    DblCurrentPeriod16 As Double, DblCurrentPeriod17 As Double, DblCurrentPeriod18 As Double, DblCurrentPeriod19 As Double, DblCurrentPeriod20 As Double,
                    DblCurrentPeriod21 As Double, DblCurrentPeriod22 As Double, DblCurrentPeriod23 As Double, DblCurrentPeriod24 As Double

                DblCurrentOpening = Val(cls00Regional.Nothing_toString(vDs02Coa.Tables(0).Rows(i)!CurrentOpening))

                If cls00Regional.Nothing_toString(vDs02Coa.Tables(0).Rows(i)!Sequence1) = "BS" Then
                    DblCurrentOpening = Val(cls00Regional.Nothing_toString(vDs02Coa.Tables(0).Rows(i)!CurrentYear))
                End If

                DblCurrentPeriod01 = 0
                DblCurrentPeriod02 = 0
                DblCurrentPeriod03 = 0
                DblCurrentPeriod04 = 0
                DblCurrentPeriod05 = 0
                DblCurrentPeriod06 = 0
                DblCurrentPeriod07 = 0
                DblCurrentPeriod08 = 0
                DblCurrentPeriod09 = 0
                DblCurrentPeriod10 = 0
                DblCurrentPeriod11 = 0
                DblCurrentPeriod12 = 0
                DblCurrentPeriod13 = 0
                DblCurrentPeriod14 = 0
                DblCurrentPeriod15 = 0
                DblCurrentPeriod16 = 0
                DblCurrentPeriod17 = 0
                DblCurrentPeriod18 = 0
                DblCurrentPeriod19 = 0
                DblCurrentPeriod20 = 0
                DblCurrentPeriod21 = 0
                DblCurrentPeriod22 = 0
                DblCurrentPeriod23 = 0
                DblCurrentPeriod24 = 0

                Dim str As String = " update m02ChartOfAccounts set CurrentOpening=" & DblCurrentOpening & ",CurrentPeriod01=" & DblCurrentPeriod01 & ",CurrentPeriod02=" & DblCurrentPeriod02 & ", CurrentPeriod03 = " & DblCurrentPeriod03 & ", CurrentPeriod04 = " & DblCurrentPeriod04 &
                                    ",CurrentPeriod05=" & DblCurrentPeriod05 & ",CurrentPeriod06=" & DblCurrentPeriod06 & ",CurrentPeriod07=" & DblCurrentPeriod07 & ",CurrentPeriod08=" & DblCurrentPeriod08 & ",CurrentPeriod09=" & DblCurrentPeriod09 & ",CurrentPeriod10=" & DblCurrentPeriod10 &
                                    ",CurrentPeriod11=" & DblCurrentPeriod11 & ",CurrentPeriod12=" & DblCurrentPeriod12 & ",CurrentPeriod13=" & DblCurrentPeriod13 & ",CurrentPeriod14=" & DblCurrentPeriod14 & ",CurrentPeriod15=" & DblCurrentPeriod15 & ",CurrentPeriod16=" & DblCurrentPeriod16 & ",CurrentPeriod17=" & DblCurrentPeriod17 &
                                    ",CurrentPeriod18=" & DblCurrentPeriod18 & ",CurrentPeriod19=" & DblCurrentPeriod19 & ",CurrentPeriod20=" & DblCurrentPeriod20 & ",CurrentPeriod21=" & DblCurrentPeriod21 & ",CurrentPeriod22=" & DblCurrentPeriod22 & ",CurrentPeriod23=" & DblCurrentPeriod23 & ",CurrentPeriod24=" & DblCurrentPeriod24 &
                                    " ,CurrentYear=0,CurrentPeriod=0,RangePeriod=0,PreviousPeriod=0,PrevToDate=0,ExPeriod00=0," &
                                    "ExPeriod01=0,ExPeriod02=0,ExPeriod03=0,ExPeriod04=0,ExPeriod05=0,ExPeriod06=0,ExPeriod07=0," &
                                    "ExPeriod08=0,ExPeriod09=0,ExPeriod10=0,ExPeriod11=0,ExPeriod12=0,ExPeriod13=0,ExPeriod14=0," &
                                    "ExPeriod15=0,ExPeriod16=0,ExPeriod17=0,ExPeriod18=0,ExPeriod19=0,ExPeriod20=0,ExPeriod21=0," &
                                    "ExPeriod22=0,ExPeriod23=0,ExPeriod24=0,OrgCurrentOpening=0,OrgCurrentPeriod01=0," &
                                    "OrgCurrentPeriod02=0,OrgCurrentPeriod03=0,OrgCurrentPeriod04=0,OrgCurrentPeriod05=0," &
                                    "OrgCurrentPeriod06=0,OrgCurrentPeriod07=0,OrgCurrentPeriod08=0,OrgCurrentPeriod09=0," &
                                    "OrgCurrentPeriod10=0,OrgCurrentPeriod11=0,OrgCurrentPeriod12=0,OrgCurrentPeriod13=0," &
                                    "OrgCurrentPeriod14=0,OrgCurrentPeriod15=0,OrgCurrentPeriod16=0,OrgCurrentPeriod17=0," &
                                    "OrgCurrentPeriod18=0,OrgCurrentPeriod19=0,OrgCurrentPeriod20=0,OrgCurrentPeriod21=0," &
                                    "OrgCurrentPeriod22=0,OrgCurrentPeriod23=0,OrgCurrentPeriod24=0 " &
                                    "where code =" & cls00Regional.Nothing_toString(vDs02Coa.Tables(0).Rows(i)!COACode)
                If cls00Connection.UpdateData(str, vpConnStr) = False Then MsgBox("update m02ChartOfAccounts error !")

            Next i

            If vpMod0226 = True Then
                Call Account_Grp_Close("m02COAGroup")
                Call Account_Grp_Close("m02COAGroupDet")
            End If
            vDs02Coa.Clear()
            vDs02Coa.Dispose()

        Catch ex As Exception
            MsgBox("<z02Accounts.Account_Close> " & ex.Message)
        End Try
    End Sub
    'finish
    Sub Account_Grp_Close(ByVal pTable As String) '[ANDREW] 310309 1810 ST0903-37
        Try
            Dim LSsql As String, LDs02COAGrp As New DataSet, LDs02Gl As New DataSet

            LSsql = "SELECT * FROM " & pTable
            LDs02COAGrp = cls00Connection.getDataSet(LSsql, vpConnStr)

            If LDs02COAGrp.Tables(0).Rows.Count > 0 Then
                For i = 0 To LDs02COAGrp.Tables(0).Rows.Count - 1
                    LSsql = "SELECT LEFT(B.Sequence,2) AS Seq, * FROM m02ChartOfAccounts A, m02Gl B " _
                          & "WHERE A.GlID = B.GlID " _
                          & "AND A.LedgerCode = '" & cls00Regional.String_Filter(cls00Regional.Nothing_toString(LDs02COAGrp.Tables(0).Rows(i)!ledgerCode)) & "' " _
                          & "AND A.SubLedgerCode = '" & cls00Regional.String_Filter(cls00Regional.Nothing_toString(LDs02COAGrp.Tables(0).Rows(i)!subLedgerCode)) & "' "
                    LDs02Gl = cls00Connection.getDataSet(LSsql, vpConnStr)
                    Dim DblCurrentOpening As Double, DblCurrentPeriod01 As Double, DblCurrentPeriod02 As Double, DblCurrentPeriod03 As Double, DblCurrentPeriod04 As Double, DblCurrentPeriod05 As Double,
                      DblCurrentPeriod06 As Double, DblCurrentPeriod07 As Double, DblCurrentPeriod08 As Double, DblCurrentPeriod09 As Double, DblCurrentPeriod10 As Double,
                      DblCurrentPeriod11 As Double, DblCurrentPeriod12 As Double, DblCurrentPeriod13 As Double, DblCurrentPeriod14 As Double, DblCurrentPeriod15 As Double,
                      DblCurrentPeriod16 As Double, DblCurrentPeriod17 As Double, DblCurrentPeriod18 As Double, DblCurrentPeriod19 As Double, DblCurrentPeriod20 As Double,
                      DblCurrentPeriod21 As Double, DblCurrentPeriod22 As Double, DblCurrentPeriod23 As Double, DblCurrentPeriod24 As Double

                    DblCurrentOpening = Val(cls00Regional.Nothing_toString(LDs02COAGrp.Tables(0).Rows(i)!CurrentOpening))

                    If LDs02Gl.Tables(0).Rows.Count > 0 Then
                        If cls00Regional.Nothing_toString(LDs02Gl.Tables(0).Rows(0)!Seq) = "BS" Then
                            DblCurrentOpening = Val(cls00Regional.Nothing_toString(LDs02Gl.Tables(0).Rows(0)!CurrentYear))
                        End If
                    End If
                    DblCurrentPeriod01 = 0
                    DblCurrentPeriod02 = 0
                    DblCurrentPeriod03 = 0
                    DblCurrentPeriod04 = 0
                    DblCurrentPeriod05 = 0
                    DblCurrentPeriod06 = 0
                    DblCurrentPeriod07 = 0
                    DblCurrentPeriod08 = 0
                    DblCurrentPeriod09 = 0
                    DblCurrentPeriod10 = 0
                    DblCurrentPeriod11 = 0
                    DblCurrentPeriod12 = 0
                    DblCurrentPeriod13 = 0
                    DblCurrentPeriod14 = 0
                    DblCurrentPeriod15 = 0
                    DblCurrentPeriod16 = 0
                    DblCurrentPeriod17 = 0
                    DblCurrentPeriod18 = 0
                    DblCurrentPeriod19 = 0
                    DblCurrentPeriod20 = 0
                    DblCurrentPeriod21 = 0
                    DblCurrentPeriod22 = 0
                    DblCurrentPeriod23 = 0
                    DblCurrentPeriod24 = 0
                    Dim str As String = " update " & pTable & " set CurrentOpening=" & DblCurrentOpening & ",CurrentPeriod01=" & DblCurrentPeriod01 & ",CurrentPeriod02=" & DblCurrentPeriod02 & ", CurrentPeriod03 = " & DblCurrentPeriod03 & ", CurrentPeriod04 = " & DblCurrentPeriod04 &
                                    ",CurrentPeriod05=" & DblCurrentPeriod05 & ",CurrentPeriod06=" & DblCurrentPeriod06 & ",CurrentPeriod07=" & DblCurrentPeriod07 & ",CurrentPeriod08=" & DblCurrentPeriod08 & ",CurrentPeriod09=" & DblCurrentPeriod09 & ",CurrentPeriod10=" & DblCurrentPeriod10 &
                                    ",CurrentPeriod11=" & DblCurrentPeriod11 & ",CurrentPeriod12=" & DblCurrentPeriod12 & ",CurrentPeriod13=" & DblCurrentPeriod13 & ",CurrentPeriod14=" & DblCurrentPeriod14 & ",CurrentPeriod15=" & DblCurrentPeriod15 & ",CurrentPeriod16=" & DblCurrentPeriod16 & ",CurrentPeriod17=" & DblCurrentPeriod17 &
                                    ",CurrentPeriod18=" & DblCurrentPeriod18 & ",CurrentPeriod19=" & DblCurrentPeriod19 & ",CurrentPeriod20=" & DblCurrentPeriod20 & ",CurrentPeriod21=" & DblCurrentPeriod21 & ",CurrentPeriod22=" & DblCurrentPeriod22 & ",CurrentPeriod23=" & DblCurrentPeriod23 & ",CurrentPeriod24=" & DblCurrentPeriod24 &
                                    "  where code =" & cls00Regional.Nothing_toString(LDs02COAGrp.Tables(0).Rows(i)!code)
                    If cls00Connection.UpdateData(str, vpConnStr) = False Then MsgBox("update " & pTable & " error !")
                Next i
            End If

            LDs02COAGrp.Clear()
            LDs02COAGrp.Dispose()
            LDs02Gl.Clear()
            LDs02Gl.Dispose()
        Catch ex As Exception
            MsgBox("<z02Accounts.Account_Grp_Close> " & ex.Message)
        End Try
    End Sub
    'finish
    Function Account_Reopen(ByVal openYear As String) As Boolean
        Account_Reopen = False
        Try
            Dim vDs02HistoryCoa As New DataSet
            ' Select all records of current year in account history that is not null
            vDs02HistoryCoa = cls00Connection.getDataSet("SELECT CurrentOpening,LedgerCode,SubLedgerCode FROM m02HistoryCoa WHERE " &
                      "CurrentOpening IS NOT NULL AND AccYear = '" & vppPeriodCurYear & "' ", vpConnStr)

            ' If no matching records found, inform the user
            If vDs02HistoryCoa.Tables(0).Rows.Count <= 0 Then
                MsgBox("The Chart of Accounts' opening fields of year " & vppPeriodCurYear & vbCrLf &
                       "can not be found in history table [m02HistoryCoa]!", vbInformation)

            Else

                If cls00Connection.UpdateData(" update m02ChartOfAccounts set CurrentOpening=0,CurrentPeriod01=0,CurrentPeriod02=0, CurrentPeriod03 = 0, CurrentPeriod04 = 0" &
                                    ",CurrentPeriod05=0,CurrentPeriod06=0,CurrentPeriod07=0,CurrentPeriod08=0,CurrentPeriod09=0,CurrentPeriod10=0" &
                                    ",CurrentPeriod11=0,CurrentPeriod12=0,CurrentPeriod13=0,CurrentPeriod14=0,CurrentPeriod15=0,CurrentPeriod16=0,CurrentPeriod17=0" &
                                    ",CurrentPeriod18=0,CurrentPeriod19=0,CurrentPeriod20=0,CurrentPeriod21=0,CurrentPeriod22=0,CurrentPeriod23=0,CurrentPeriod24=0" &
                                    " ,CurrentYear=0,CurrentPeriod=0,RangePeriod=0,PreviousPeriod=0,PrevToDate=0,ExPeriod00=0," &
                                    "ExPeriod01=0,ExPeriod02=0,ExPeriod03=0,ExPeriod04=0,ExPeriod05=0,ExPeriod06=0,ExPeriod07=0," &
                                    "ExPeriod08=0,ExPeriod09=0,ExPeriod10=0,ExPeriod11=0,ExPeriod12=0,ExPeriod13=0,ExPeriod14=0," &
                                    "ExPeriod15=0,ExPeriod16=0,ExPeriod17=0,ExPeriod18=0,ExPeriod19=0,ExPeriod20=0,ExPeriod21=0," &
                                    "ExPeriod22=0,ExPeriod23=0,ExPeriod24=0,OrgCurrentOpening=0,OrgCurrentPeriod01=0," &
                                    "OrgCurrentPeriod02=0,OrgCurrentPeriod03=0,OrgCurrentPeriod04=0,OrgCurrentPeriod05=0," &
                                    "OrgCurrentPeriod06=0,OrgCurrentPeriod07=0,OrgCurrentPeriod08=0,OrgCurrentPeriod09=0," &
                                    "OrgCurrentPeriod10=0,OrgCurrentPeriod11=0,OrgCurrentPeriod12=0,OrgCurrentPeriod13=0," &
                                    "OrgCurrentPeriod14=0,OrgCurrentPeriod15=0,OrgCurrentPeriod16=0,OrgCurrentPeriod17=0," &
                                    "OrgCurrentPeriod18=0,OrgCurrentPeriod19=0,OrgCurrentPeriod20=0,OrgCurrentPeriod21=0," &
                                    "OrgCurrentPeriod22=0,OrgCurrentPeriod23=0,OrgCurrentPeriod24=0 where 1=1 ", vpConnStr) = False Then MsgBox(" ZERO OFF COA ERROR! ")


                ' Else proceed to copy currentopening for history table to chart of account
                If cls00Connection.UpdateData(" update m02ChartOfAccounts set CurrentOpening=b.CurrentOpening,CurrentPeriod01=b.CurrentPeriod01,CurrentPeriod02=b.CurrentPeriod02, CurrentPeriod03 = b.CurrentPeriod03, CurrentPeriod04 = b.CurrentPeriod04" &
                                   ",CurrentPeriod05=b.CurrentPeriod05,CurrentPeriod06=b.CurrentPeriod06,CurrentPeriod07=b.CurrentPeriod07,CurrentPeriod08=b.CurrentPeriod08,CurrentPeriod09=b.CurrentPeriod09,CurrentPeriod10=b.CurrentPeriod10" &
                                   ",CurrentPeriod11=b.CurrentPeriod11,CurrentPeriod12=b.CurrentPeriod12,CurrentPeriod13=b.CurrentPeriod13,CurrentPeriod14=b.CurrentPeriod14,CurrentPeriod15=b.CurrentPeriod15,CurrentPeriod16=b.CurrentPeriod16,CurrentPeriod17=b.CurrentPeriod17" &
                                   ",CurrentPeriod18=b.CurrentPeriod18,CurrentPeriod19=b.CurrentPeriod19,CurrentPeriod20=b.CurrentPeriod20,CurrentPeriod21=b.CurrentPeriod21,CurrentPeriod22=b.CurrentPeriod22,CurrentPeriod23=b.CurrentPeriod23,CurrentPeriod24=b.CurrentPeriod24" &
                                   " ,CurrentYear=b.CurrentYear,CurrentPeriod=b.CurrentPeriod,RangePeriod=b.RangePeriod,PreviousPeriod=b.PreviousPeriod,PrevToDate=b.PrevToDate,ExPeriod00=b.ExPeriod00," &
                                   "ExPeriod01=b.ExPeriod01,ExPeriod02=b.ExPeriod02,ExPeriod03=b.ExPeriod03,ExPeriod04=b.ExPeriod04,ExPeriod05=b.ExPeriod05,ExPeriod06=b.ExPeriod06,ExPeriod07=b.ExPeriod07," &
                                   "ExPeriod08=b.ExPeriod08,ExPeriod09=b.ExPeriod09,ExPeriod10=b.ExPeriod10,ExPeriod11=b.ExPeriod11,ExPeriod12=b.ExPeriod12,ExPeriod13=b.ExPeriod13,ExPeriod14=b.ExPeriod14," &
                                   "ExPeriod15=b.ExPeriod15,ExPeriod16=b.ExPeriod16,ExPeriod17=b.ExPeriod17,ExPeriod18=b.ExPeriod18,ExPeriod19=b.ExPeriod19,ExPeriod20=b.ExPeriod20,ExPeriod21=b.ExPeriod21," &
                                   "ExPeriod22=b.ExPeriod22,ExPeriod23=b.ExPeriod23,ExPeriod24=b.ExPeriod24,OrgCurrentOpening=b.OrgCurrentOpening,OrgCurrentPeriod01=b.OrgCurrentPeriod01," &
                                   "OrgCurrentPeriod02=b.OrgCurrentPeriod02,OrgCurrentPeriod03=b.OrgCurrentPeriod03,OrgCurrentPeriod04=b.OrgCurrentPeriod04,OrgCurrentPeriod05=b.OrgCurrentPeriod05," &
                                   "OrgCurrentPeriod06=b.OrgCurrentPeriod06,OrgCurrentPeriod07=b.OrgCurrentPeriod07,OrgCurrentPeriod08=b.OrgCurrentPeriod08,OrgCurrentPeriod09=b.OrgCurrentPeriod09," &
                                   "OrgCurrentPeriod10=b.OrgCurrentPeriod10,OrgCurrentPeriod11=b.OrgCurrentPeriod11,OrgCurrentPeriod12=b.OrgCurrentPeriod12,OrgCurrentPeriod13=b.OrgCurrentPeriod13," &
                                   "OrgCurrentPeriod14=b.OrgCurrentPeriod14,OrgCurrentPeriod15=b.OrgCurrentPeriod15,OrgCurrentPeriod16=b.OrgCurrentPeriod16,OrgCurrentPeriod17=b.OrgCurrentPeriod17," &
                                   "OrgCurrentPeriod18=b.OrgCurrentPeriod18,OrgCurrentPeriod19=b.OrgCurrentPeriod19,OrgCurrentPeriod20=b.OrgCurrentPeriod20,OrgCurrentPeriod21=b.OrgCurrentPeriod21," &
                                   "OrgCurrentPeriod22=b.OrgCurrentPeriod22,OrgCurrentPeriod23=b.OrgCurrentPeriod23,OrgCurrentPeriod24=b.OrgCurrentPeriod24 from m02ChartOfAccounts a,m02HistoryCoa b where a.ledgercode=b.ledgercode and a.subledgercode=b.subledgercode and b.AccYear = '" & openYear & "' ", vpConnStr) = False Then MsgBox(" ZERO OFF COA ERROR! ")
                'For I = 0 To vDs02HistoryCoa.Tables(0).Rows.Count - 1
                '    If cls00Connection.UpdateData("UPDATE m02ChartofAccounts SET CurrentOpening = " & Val(cls00Regional.Nothing_toString(vDs02HistoryCoa.Tables(0).Rows(I)!CurrentOpening)) & _
                '                    " WHERE LedgerCode = '" & cls00Regional.Nothing_toString(vDs02HistoryCoa.Tables(0).Rows(I)!ledgerCode) & "' AND SubLedgerCode = '" & cls00Regional.Nothing_toString(vDs02HistoryCoa.Tables(0).Rows(I)!subLedgerCode) & "' ", vpConnStr) = False Then MsgBox("UPDATE m02ChartofAccounts ERROR!")

                'Next I

                ' Set the Current Retain Earning Ledger's opening field to 0
                If cls00Connection.UpdateData("UPDATE m02ChartofAccounts SET CurrentOpening = 0 " &
                                        " WHERE LedgerCode = '" & vppLedgerRetainEarning & "' ", vpConnStr) = False Then MsgBox("UPDATE m02ChartofAccounts ERROR!")

                If cls00Connection.UpdateData("UPDATE m02ChartofAccounts SET RetainEarning = 0 " &
                                       " WHERE RetainEarning=1 ", vpConnStr) = False Then MsgBox("UPDATE m02ChartofAccounts ERROR!")

                vDs02HistoryCoa.Clear()
                vDs02HistoryCoa = cls00Connection.getDataSet("select * from m02HistoryCoa where  RetainEarning = 1 and AccYear = '" & openYear & "' ", vpConnStr)
                If vDs02HistoryCoa.Tables(0).Rows.Count > 0 Then
                    If vDs02HistoryCoa.Tables(0).Rows(0)!subledgercode Is Nothing Then
                        If cls00Connection.UpdateData("UPDATE m02ChartofAccounts SET RetainEarning = 1 " &
                                           " WHERE ledgercode='" & cls00Regional.Nothing_toString(vDs02HistoryCoa.Tables(0).Rows(0)!ledgercode) & "' and subledgercode is null ", vpConnStr) = False Then MsgBox("UPDATE m02ChartofAccounts ERROR!")
                    Else
                        If cls00Connection.UpdateData("UPDATE m02ChartofAccounts SET RetainEarning = 1 " &
                                          " WHERE ledgercode='" & cls00Regional.Nothing_toString(vDs02HistoryCoa.Tables(0).Rows(0)!ledgercode) & "' and subledgercode='" & cls00Regional.Nothing_toString(vDs02HistoryCoa.Tables(0).Rows(0)!subledgercode) & "' ", vpConnStr) = False Then MsgBox("UPDATE m02ChartofAccounts ERROR!")
                    End If
                End If
                Account_Reopen = True
            End If

            vDs02HistoryCoa.Clear() : vDs02HistoryCoa.Dispose()
        Catch ex As Exception
            MsgBox("<z02Accounts.Account_Reopen> " & ex.Message)
        End Try
    End Function
    'finish
    Public Function PCheckSource(ByVal DsTemp As DataSet, ByVal prompt As Boolean) As Boolean
        Try
            PCheckSource = False
            If Strings.Left(GetDsValue(DsTemp, "source"), 2) = "ZW" And GetDsValue(DsTemp, "SOURCEREF") <> "" Then
                If prompt Then MsgBox("Update/Reverse NOT ALLOWED" & Chr(13) & "Please EDIT from the Source Document" & Chr(13) & "Source : " & GetDsValue(DsTemp, "source") & Chr(13) & "Source Ref : " & GetDsValue(DsTemp, "SOURCEREF"), vbCritical)
                Exit Function
            End If
            PCheckSource = True
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function pCheckRICSStatus(ByVal RentalID As String) As String
        Dim vCheckRICS As New DataSet

        vCheckRICS = cls00Connection.getDataSet("SELECT poststatus,rentitemid FROM [m21RentalItems] WHERE RentItemID = '" & RentalID & "' ", vpConnStr)

        If vCheckRICS.Tables(0).Rows.Count <= 0 Then
            pCheckRICSStatus = ""
        Else
            pCheckRICSStatus = GetDsValue(vCheckRICS, "poststatus")
        End If

    End Function

    Public Function Account_getTransactionID() As Decimal
        Account_getTransactionID = 0
        Dim dsAccSetup As DataSet = cls00Connection.getDataSet("select * from m02ACCSetup")
        If RowCount(dsAccSetup) > 0 Then
            Dim newTransactionID As Decimal = Val(GetDsValue(dsAccSetup, "TransactionID")) + 1
            cls00Connection.UpdateData("update m02ACCSetup set TransactionID=isnull(TransactionID,0) + 1 ")
            Account_getTransactionID = newTransactionID
        End If
    End Function

    Public Function pDefLedgerComAccStock(ByVal SubCode As String, ByVal ModuleType As String, ByVal CompanyID As String, ByVal StockID As String, ByVal StockLedgerType As String) As String
        Try
            pDefLedgerComAccStock = ""
            Dim dsCompanyDefaultLedger As DataSet
            dsCompanyDefaultLedger = cls00Connection.getDataSet("SELECT Ledger FROM m03CompanyDefaultLedger where Module = '" & cls00Regional.String_Filter(ModuleType) & "' and SubCode = '" & cls00Regional.String_Filter(SubCode) & "' and CompanyID = '" & cls00Regional.String_Filter(CompanyID) & "' ")

            If RowCount(dsCompanyDefaultLedger) > 0 Then
                pDefLedgerComAccStock = GetDsValue(dsCompanyDefaultLedger, "Ledger")
            Else
                'if not exists, get from stock
                Dim dsStock As DataSet
                dsStock = cls00Connection.getDataSet("SELECT Cgldgr, Ssldgr from m14Stock where StockID = '" & cls00Regional.String_Filter(StockID) & "' ")
                If RowCount(dsStock) > 0 Then
                    If StockLedgerType = "Cgldgr" Then
                        pDefLedgerComAccStock = GetDsValue(dsStock, "Cgldgr")
                    ElseIf StockLedgerType = "Ssldgr" Then
                        pDefLedgerComAccStock = GetDsValue(dsStock, "Ssldgr")
                    End If
                End If

                dsStock.Clear()
                dsStock.Dispose()
            End If

            If pDefLedgerComAccStock.Trim = "" Then
                If StockLedgerType = "Cgldgr" Then
                    pDefLedgerComAccStock = vppLedgerStockCogs
                ElseIf StockLedgerType = "Ssldgr" Then
                    pDefLedgerComAccStock = vppLedgerStockSales
                End If
            End If

            dsCompanyDefaultLedger.Clear()
            dsCompanyDefaultLedger.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function m02Accounts_getStockQuoteCodeByQuantity(ByVal pStockID As String, ByVal pDocDate As String, ByVal pSupplierType As String, ByVal pSupplierCode As String, ByVal pQuantity As Decimal) As String
        m02Accounts_getStockQuoteCodeByQuantity = 0
        If IsDate(pDocDate) Then
            Dim strSql As String = "select * from m14StockQuote where STOCKID='" & cls00Regional.String_Filter(pStockID) & "' And (QuoteDate is null Or QuoteDate<=CONVERT(smalldatetime, '" & pDocDate & "', 103)) And (ValidToDate is null Or ValidToDate>=CONVERT(smalldatetime, '" & pDocDate & "', 103))"
            Dim dsStockQuote = cls00Connection.getDataSet(strSql & " And SupplierType='" & cls00Regional.String_Filter(pSupplierType) & "' And SupplierCode='" & cls00Regional.String_Filter(pSupplierCode) & "' And MinimumOrder<=" & pQuantity & " Order by IsNull(SpecialPrice, 0) Desc, MinimumOrder Desc, QuoteDate Desc")
            'If RowCount(dsStockQuote) <= 0 Then
            '    dsStockQuote = cls00Connection.getDataSet(strSql & " And (SupplierType is null Or SupplierType='') And (SupplierCode is null Or  SupplierCode='') And MinimumOrder<=" & pQuantity & " Order by QuoteDate Desc")
            'End If

            If RowCount(dsStockQuote) > 0 Then
                m02Accounts_getStockQuoteCodeByQuantity = Val(GetDsValue(dsStockQuote, "code"))
            End If

            dsStockQuote.Clear()
            dsStockQuote.Dispose()

        End If
    End Function

    Public Function m02Accounts_getMaterialQuoteCodeByQuantity(ByVal pStockID As String, ByVal pDocDate As String, ByVal pSupplierType As String, ByVal pSupplierCode As String, ByVal pQuantity As Decimal) As String
        m02Accounts_getMaterialQuoteCodeByQuantity = 0
        If IsDate(pDocDate) Then
            Dim strSql As String = "select * from m12MaterialQuote where StockId=N'" & cls00Regional.String_Filter(pStockID) & "' and Status='A' and (SupplierCode='' or SupplierCode=N'" & cls00Regional.String_Filter(pSupplierCode) & "') And MinimumOrder<=" & pQuantity
            If IsDate(pDocDate) Then
                strSql = strSql & " and convert(date,QuoteDate,103)<=convert(date,'" & CDate(pDocDate).ToString("dd/MM/yyyy") & "',103) and (convert(date,'" & CDate(pDocDate).ToString("dd/MM/yyyy") & "',103)<=convert(date,ValidToDate,103) or ValidToDate is null)"
            End If

            strSql = strSql & " ORDER BY IsNull(SpecialPrice, 0) Desc, MinimumOrder Desc, QuoteDate Desc"

            Dim dsMaterialQuote As DataSet = cls00Connection.getDataSet(strSql)
            If RowCount(dsMaterialQuote) > 0 Then
                m02Accounts_getMaterialQuoteCodeByQuantity = Val(GetDsValue(dsMaterialQuote, "code"))
            End If

            dsMaterialQuote.Clear()
            dsMaterialQuote.Dispose()

        End If
    End Function

    Public Function GetBankCharge(ByVal pSettlementType As String, ByVal pRefMonitor As String, ByVal pAmount As Decimal, ByVal pBankChargeRate As Decimal) As Decimal
        GetBankCharge = 0

        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT * FROM m01SettleType WHERE SettleType='" & cls00Regional.String_Filter(pSettlementType) & "'")
        If RowCount(dsTmp) < 0 Then Exit Function

        Dim CustBankChargeGSTInc As Boolean = CBool(IIf(GetDsValue(dsTmp, "CustBankChargeGSTInc") = "", False, GetDsValue(dsTmp, "CustBankChargeGSTInc")))
        Dim GstRate As Decimal = Val(cls00Common.pGetFiledValue("m02RefMonitor", "GSTRate", "RefType", pRefMonitor, vpConnStr))

        If CustBankChargeGSTInc Then
            GetBankCharge = pAmount * pBankChargeRate / 100
        Else
            GetBankCharge = pAmount * pBankChargeRate / 100 * (100 + GstRate) / 100
        End If

        dsTmp.Clear()
        dsTmp.Dispose()

    End Function

    Public Function m02Quote_SoPoDetSTIDGetSONumber(ByVal pSoDetCode As Integer) As String
        m02Quote_SoPoDetSTIDGetSONumber = ""
        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT SONumber FROM m02SODEt WHERE SrcSQLCode=" & pSoDetCode)
        If RowCount(dsTmp) > 0 Then
            m02Quote_SoPoDetSTIDGetSONumber = GetDsValue(dsTmp, "SONumber")
        End If
        dsTmp.Clear()
        dsTmp.Dispose()
    End Function


    Public Sub m02Quote_InsertSoDetRevLog(ByVal pSoNumber As String, ByVal pSubCode As String, ByVal pRefType As String, ByVal pCostCode As String,
                                       ByVal pItemCode As String, ByVal pDescription As String, ByVal pCurrency As String, ByVal pQuantityOrder As Decimal,
                                       ByVal pUnitOriginal As Decimal, ByVal pPoSqlCode As Decimal, ByVal pPoNumber As String, ByVal pAction As String,
                                       ByVal pRefSqlCode As Decimal, ByVal pOrigRefType As String, ByVal pReplaceQuantity As Integer)
        Dim Revision As Integer = m02Quote_GetSoCurrentRev(pSoNumber)
        Dim SubRevision As Integer = m02QUote_GetSoMaxSubRevision(pSoNumber) + 1

        Dim initSqlCode As Integer = cls00Common.InitSqlCode("M02QuoteDET_REV", "SoNumber", "SubRevStaff", vpStaffId, vpConnStr)
        If DBSetNull2Zero("M02QuoteDET_REV", "Code", initSqlCode) = False Then MsgBox("SET NUMBERIC ERROR !")

        Dim conn As New SqlConnection(vpConnStr)

        Try
            Dim strSql As String = " UPDATE M02QuoteDET_REV SET " &
                                    " SoNumber =@SoNumber, " &
                                    " SubCode =@SubCode, " &
                                    " RefType =@RefType, " &
                                    " CostCode =@CostCode, " &
                                    " ItemCode =@ItemCode, " &
                                    " Description =@Description, " &
                                    " Currency =@Currency, " &
                                    " QuantityOrder =@QuantityOrder, " &
                                    " UnitOriginal =@UnitOriginal, " &
                                    " POSQLCode =@POSQLCode, " &
                                    " PONumber =@PONumber, " &
                                    " Action =@Action, " &
                                    " RefSqlCode =@RefSqlCode, " &
                                    " Revision =@Revision, " &
                                    " SubRevision =@SubRevision, " &
                                    " SubRevDate =GetDate(), " &
                                    " SubRevStaff =@SubRevStaff, " &
                                    " OrigRefType =@OrigRefType " &
                                    " WHERE Code =@Code "

            ' Establish Connection
            conn.Open()

            Dim dsFieldLength As New DataSet
            dsFieldLength = pGetTableFields("M02QuoteDET_REV", vpConnStr)


            ' Create SQL Command
            Dim cmdSql As SqlCommand = conn.CreateCommand()
            cmdSql.CommandText = strSql

            ' Add Parameters
            cmdSql.Parameters.Add(New SqlParameter("@SoNumber", SqlDbType.NVarChar)).Value = Strings.Left(pSoNumber, pGetFieldLength(dsFieldLength, "Description"))
            cmdSql.Parameters.Add(New SqlParameter("@SubCode", SqlDbType.NVarChar)).Value = Strings.Left(pSubCode, pGetFieldLength(dsFieldLength, "SubCode"))
            cmdSql.Parameters.Add(New SqlParameter("@RefType", SqlDbType.NVarChar)).Value = Strings.Left(pRefType, pGetFieldLength(dsFieldLength, "RefType"))
            cmdSql.Parameters.Add(New SqlParameter("@CostCode", SqlDbType.NVarChar)).Value = Strings.Left(pCostCode, pGetFieldLength(dsFieldLength, "CostCode"))
            cmdSql.Parameters.Add(New SqlParameter("@ItemCode", SqlDbType.NVarChar)).Value = Strings.Left(pItemCode, pGetFieldLength(dsFieldLength, "ItemCode"))
            cmdSql.Parameters.Add(New SqlParameter("@Description", SqlDbType.NVarChar)).Value = Strings.Left(pDescription, pGetFieldLength(dsFieldLength, "Description"))
            cmdSql.Parameters.Add(New SqlParameter("@Currency", SqlDbType.NVarChar)).Value = Strings.Left(pCurrency, pGetFieldLength(dsFieldLength, "Currency"))
            If pAction = "REPLACEADD" Then
                pQuantityOrder = pReplaceQuantity
            End If
            cmdSql.Parameters.Add(New SqlParameter("@QuantityOrder", SqlDbType.NVarChar)).Value = pQuantityOrder
            cmdSql.Parameters.Add(New SqlParameter("@UnitOriginal", SqlDbType.NVarChar)).Value = pUnitOriginal
            cmdSql.Parameters.Add(New SqlParameter("@POSQLCode", SqlDbType.NVarChar)).Value = pPoSqlCode
            cmdSql.Parameters.Add(New SqlParameter("@PONumber", SqlDbType.NVarChar)).Value = Strings.Left(pPoNumber, pGetFieldLength(dsFieldLength, "PONumber"))
            cmdSql.Parameters.Add(New SqlParameter("@Action", SqlDbType.NVarChar)).Value = Strings.Left(pAction, pGetFieldLength(dsFieldLength, "Action"))
            cmdSql.Parameters.Add(New SqlParameter("@RefSqlCode", SqlDbType.Decimal)).Value = pRefSqlCode
            cmdSql.Parameters.Add(New SqlParameter("@Revision", SqlDbType.Decimal)).Value = Revision
            cmdSql.Parameters.Add(New SqlParameter("@SubRevision", SqlDbType.Decimal)).Value = SubRevision
            cmdSql.Parameters.Add(New SqlParameter("@SubRevStaff", SqlDbType.NVarChar)).Value = Strings.Left(vpStaffId, pGetFieldLength(dsFieldLength, "Description"))
            cmdSql.Parameters.Add(New SqlParameter("@OrigRefType", SqlDbType.NVarChar)).Value = Strings.Left(pOrigRefType, pGetFieldLength(dsFieldLength, "OrigRefType"))
            cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal)).Value = initSqlCode

            ' Execute Query
            cmdSql.ExecuteNonQuery()
            Call cls00Common.pProcessNullFields("M02QuoteDET_REV", vpConnStr, "code=" & initSqlCode)
        Catch ex As Exception
            Throw ex
        Finally
            ' Close Connection
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        End Try
    End Sub

    Public Function m02Quote_ItemReplacement(ByVal pCode As Decimal, ByVal pNewStockID As String, ByVal pNewPartNo As String,
                                        ByVal pNewDescription As String, ByVal pReplaceQuantity As Decimal, ByVal pLink As String,
                                             Optional pOldPoDetCode As Decimal = 0,
                                        Optional pNewPoDetCode As Decimal = 0, Optional pNewSupplierConfirmDetCode As Decimal = 0) As Boolean

        m02Quote_ItemReplacement = False
        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT * FROM m02QuoteDet WHERE CODE=" & pCode)
        If vpMod0732 And vppSoDocumentRevLog And vppItemReplacementLog Then
            m02Quote_GenSoNextRev(GetDsValue(dsTmp, "SoNumber"))
        End If

        If RowCount(dsTmp) > 0 Then
            Dim ds02So As DataSet = cls00Connection.getDataSet("SELECT * FROM m02Quote WHERE SoNumber='" & cls00Regional.String_Filter(GetDsValue(dsTmp, "SoNumber")) & "'")
            If GetDsValue(ds02So, "PostStatus") = "P" Then Call Global.z02Quote.m02Quote_Update_SLSO(ds02So, dsTmp, "U")
            Dim dsFieldLength As DataSet = pGetTableFields("m02QuoteDet", vpConnStr)
            Dim NewStockID As String = Strings.Left(pNewStockID, pGetFieldLength(dsFieldLength, "RefType"))
            Dim NewPartNo As String = Strings.Left(pNewStockID, pGetFieldLength(dsFieldLength, "ItemCode"))
            Dim NewDescription As String = Strings.Left(pNewDescription, pGetFieldLength(dsFieldLength, "Description"))

            Dim NewSoCode As Decimal = 0

            If pReplaceQuantity = Val(GetDsValue(dsTmp, "QuantityOrder")) Then
                NewSoCode = pCode
                Dim oriregtype As String = ""
                If vppRemainOriginalQuoteStockID Then
                    oriregtype = GetDsValue(dsTmp, "OrigRefType")
                    If oriregtype = "" Then
                        oriregtype = ",OrigRefType=N'" & cls00Regional.String_Filter(GetDsValue(dsTmp, "RefType")) & "' "
                    Else
                        oriregtype = ""
                    End If
                Else
                    oriregtype = ",OrigRefType=N'" & cls00Regional.String_Filter(GetDsValue(dsTmp, "RefType")) & "' "
                End If
                cls00Connection.UpdateData("UPDATE m02QuoteDet SET RefType=N'" & cls00Regional.String_Filter(NewStockID) & "', " &
                                           "ItemCode=N'" & cls00Regional.String_Filter(NewPartNo) & "', " &
                                           "Description=N'" & cls00Regional.String_Filter(NewDescription) & "'" &
                                          oriregtype &
                                           "WHERE CODE=" & pCode)

                If GetDsValue(ds02So, "PostStatus") = "P" Then Call Global.z02Quote.m02Quote_Update_SLSO(ds02So, dsTmp, "U")
            Else
                NewSoCode = cls00Common.InitSqlCode("m02QuoteDet", "SONumber", "EntryStaff", vpStaffId, vpConnStr)

                Dim Sequence As String = Global.z02Quote.m02Quote_GetNextSequence(GetDsValue(dsTmp, "SoNumber"))

                Dim Ratio As Decimal = pReplaceQuantity / Val(GetDsValue(dsTmp, "QuantityOrder"))
                Dim QuantityOrder As Decimal = pReplaceQuantity
                Dim QuantityIn As Decimal = Val(GetDsValue(dsTmp, "QuantityIn")) * Ratio
                Dim QuantityBill As Decimal = Val(GetDsValue(dsTmp, "QuantityBill")) * Ratio
                Dim ValueOriginal As Decimal = Val(GetDsValue(dsTmp, "ValueOriginal")) * Ratio
                Dim AppliedBill As Decimal = Val(GetDsValue(dsTmp, "AppliedBill")) * Ratio
                Dim OrderQty As Decimal = Val(GetDsValue(dsTmp, "OrderQty")) * Ratio
                Dim OrderOrigValue As Decimal = Val(GetDsValue(dsTmp, "OrderOrigValue")) * Ratio
                Dim CutOffQtyBill As Decimal = Val(GetDsValue(dsTmp, "CutOffQtyBill")) * Ratio

                Dim NoOfCarton As Decimal = Val(GetDsValue(dsTmp, "NoOfCarton")) * Ratio

                Dim NoDel As Decimal = Val(GetDsValue(dsTmp, "NoDel")) * Ratio

                Dim strSql As String = ""
                strSql = "UPDATE m02QuoteDet SET " &
                                "QuantityOrder=" & Val(GetDsValue(dsTmp, "QuantityOrder")) - QuantityOrder & ", " &
                                "QuantityIn=" & Val(GetDsValue(dsTmp, "QuantityIn")) - QuantityIn & ", " &
                                "QuantityBill=" & Val(GetDsValue(dsTmp, "QuantityBill")) - QuantityBill & ", " &
                                "ValueOriginal=" & Val(GetDsValue(dsTmp, "ValueOriginal")) - ValueOriginal & ", " &
                                "AppliedBill=" & Val(GetDsValue(dsTmp, "AppliedBill")) - AppliedBill & ", " &
                                "LastAddEditStaff=N'" & cls00Regional.String_Filter(vpStaffId) & "', " &
                                "LastAddEditDate=GetDate(), " &
                                "NoDel=" & Val(GetDsValue(dsTmp, "NoDel")) - NoDel & ", " &
                                "OrderQty=" & Val(GetDsValue(dsTmp, "OrderQty")) - OrderQty & ", " &
                                "OrderOrigValue=" & Val(GetDsValue(dsTmp, "OrderOrigValue")) - OrderOrigValue & ", " &
                                "NoOfCarton=" & Val(GetDsValue(dsTmp, "NoOfCarton")) - NoOfCarton & ", " &
                                "CutOffQtyBill=" & Val(GetDsValue(dsTmp, "CutOffQtyBill")) - CutOffQtyBill & " " &
                                "WHERE Code=" & pCode

                cls00Connection.UpdateData(strSql)

                Dim oriregtype As String = ""
                If vppRemainOriginalQuoteStockID Then
                    oriregtype = GetDsValue(dsTmp, "OrigRefType")
                    If oriregtype = "" Then
                        oriregtype = ",OrigRefType=Old.RefType "
                    Else
                        oriregtype = ",OrigRefType='" + oriregtype + "' "
                    End If
                Else
                    oriregtype = ",OrigRefType=Old.RefType "
                End If

                strSql = "UPDATE m02QuoteDet SET " &
                                    "SoNumber=Old.SoNumber, " &
                                    "SubCode=Old.SubCode, " &
                                    "MainRefCode=Old.MainRefCode, " &
                                    "RefType=N'" & cls00Regional.String_Filter(NewStockID) & "', " &
                                    "BillStatus=Old.BillStatus, " &
                                    "DeliverStatus=Old.DeliverStatus, " &
                                    "CostCode=Old.CostCode, " &
                                    "ItemCode=N'" & cls00Regional.String_Filter(NewPartNo) & "', " &
                                    "DetailCode=Old.DetailCode, " &
                                    "Sequence=N'" & cls00Regional.String_Filter(Sequence) & "', " &
                                    "Description=N'" & cls00Regional.String_Filter(NewDescription) & "', " &
                                    "Comments=Old.Comments, " &
                                    "Currency=Old.Currency, " &
                                    "QuantityOrder=" & QuantityOrder & ", " &
                                    "QuantityIn=" & QuantityIn & ", " &
                                    "QuantityBill=" & QuantityBill & ", " &
                                    "UnitMs=Old.UnitMs, " &
                                    "UnitOriginal=Old.UnitOriginal, " &
                                    "ValueOriginal=" & ValueOriginal & ", " &
                                    "AppliedBill=" & AppliedBill & ", " &
                                    "LedgerCode=Old.LedgerCode, " &
                                    "LedgerName=Old.LedgerName, " &
                                    "SubType=Old.SubType, " &
                                    "DiscP=Old.DiscP, " &
                                    "MatrixCode=Old.MatrixCode, " &
                                    "Level=Old.Level, " &
                                    "Col1=Old.Col1, " &
                                    "Col2=Old.Col2, " &
                                    "Col3=Old.Col3, " &
                                    "Col4=Old.Col4, " &
                                    "Col5=Old.Col5, " &
                                    "Col6=Old.Col6, " &
                                    "EntryStaff=N'" & cls00Regional.String_Filter(vpStaffId) & "', " &
                                    "EntryDate=GetDate(), " &
                                    "LastAddEditStaff=N'" & cls00Regional.String_Filter(vpStaffId) & "', " &
                                    "LastAddEditDate=GetDate(), " &
                                    "KSt=Old.KSt, " &
                                    "MenuGroupID=Old.MenuGroupID, " &
                                    "MenuGroupName=Old.MenuGroupName, " &
                                    "MenuItemID=Old.MenuItemID, " &
                                    "MenuItemDesc=Old.MenuItemDesc, " &
                                    "FoodItemDesc=Old.FoodItemDesc, " &
                                    "SubLedgerCode=Old.SubLedgerCode, " &
                                    "SourceSQLID=Old.SourceSQLID, " &
                                    "POSQLCode=" & pNewPoDetCode & ", " &
                                    "PONumber=Old.PONumber, " &
                                    "MenuOrderID=Old.MenuOrderID, " &
                                    "EventDescrip1=Old.EventDescrip1, " &
                                    "NoDel=" & NoDel & ", " &
                                    "EventDate=Old.EventDate, " &
                                    "EventTime=Old.EventTime, " &
                                    "VendorID=Old.VendorID, " &
                                    "OrderQty=" & OrderQty & ", " &
                                    "OrderUnitMs=Old.OrderUnitMs, " &
                                    "OrderCurr=Old.OrderCurr, " &
                                    "OrderOrigPrice=Old.OrderOrigPrice, " &
                                    "OrderDiscP=Old.OrderDiscP, " &
                                    "OrderOrigValue=" & OrderOrigValue & ", " &
                                    "OrderEditStaff=Old.OrderEditStaff, " &
                                    "OrderEditDate=Old.OrderEditDate, " &
                                    "NoOfCarton=" & NoOfCarton & ", " &
                                    "WebCode=Old.WebCode, " &
                                    "PhaseNo=Old.PhaseNo, " &
                                    "CutOffQtyBill=" & CutOffQtyBill & ", " &
                                    "EC=Old.EC, " &
                                    "Origin=Old.Origin, " &
                                    "Brand=Old.Brand, " &
                                    "BrandDesc=Old.BrandDesc, " &
                                    "UnitWeight=Old.UnitWeight " &
                                 oriregtype &
                                    "FROM (SELECT * FROM m02QuoteDet WHERE CODE=" & pCode & ") Old " &
                                    "WHERE m02QuoteDet.Code=" & NewSoCode

                cls00Connection.UpdateData(strSql)

                Dim dsUpdate As DataSet = cls00Connection.getDataSet("SELECT * FROM m02QuoteDet WHERE CODE IN (" & pCode & "," & NewSoCode & ")")
                If GetDsValue(ds02So, "PostStatus") = "P" Then Call Global.z02Quote.m02Quote_Update_SLSO(ds02So, dsUpdate, "U")
                If GetDsValue(ds02So, "PostStatus") = "P" Then Call Global.z02Quote.m02Quote_Update_SLSO(ds02So, dsUpdate, "U")
                dsUpdate.Clear()
                dsUpdate.Dispose()
            End If
            If vppItemReplacementLog Then
                Call Global.z02Quote.pInsertSoRevLog("REPLACEADD", NewSoCode, pReplaceQuantity)
                Call Global.z02Quote.pInsertSoRevLog("UPDATE ADD", pCode, pReplaceQuantity)
            End If

            dsFieldLength.Clear()
            dsFieldLength.Dispose()

            ds02So.Clear()
            ds02So.Dispose()
        End If

        dsTmp.Clear()
        dsTmp.Dispose()

        m02Quote_ItemReplacement = True

    End Function

    Public Function m02Quote_GetSoCurrentRev(ByVal pSoNumber As String) As Integer
        m02Quote_GetSoCurrentRev = 0
        Try
            Dim dsSoRev As DataSet = cls00Connection.getDataSet("SELECT Max(Revision) As MaxRevision FROM M02Quote_REV WHERE SoNumber='" & cls00Regional.String_Filter(pSoNumber) & "'")
            If RowCount(dsSoRev) > 0 AndAlso Val(GetDsValue(dsSoRev, "MaxRevision")) > 0 Then
                m02Quote_GetSoCurrentRev = Val(GetDsValue(dsSoRev, "MaxRevision"))
            Else
                m02Quote_GenSoNextRev(pSoNumber)
                m02Quote_GetSoCurrentRev = 1
            End If
            dsSoRev.Clear()
            dsSoRev.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Sub m02Quote_GenSoNextRev(ByVal pSoNumber As String)
        Try
            Dim dsSoRev As DataSet = cls00Connection.getDataSet("SELECT Max(Revision) As MaxRevision FROM M02Quote_REV WHERE SoNumber='" & cls00Regional.String_Filter(pSoNumber) & "'")
            If RowCount(dsSoRev) > 0 Then
                cls00Connection.UpdateData("INSERT INTO M02Quote_REV(SoNumber, Revision, RevDate, RevStaff) Values('" & cls00Regional.String_Filter(pSoNumber) & "', " & (Val(GetDsValue(dsSoRev, "MaxRevision")) + 1) & ", GetDate(), '" & cls00Regional.String_Filter(vpStaffId) & "')")
            Else
                cls00Connection.UpdateData("INSERT INTO M02Quote_REV(SoNumber, Revision, RevDate, RevStaff) Values('" & cls00Regional.String_Filter(pSoNumber) & "', 1, GetDate(), '" & cls00Regional.String_Filter(vpStaffId) & "')")
            End If
            dsSoRev.Clear()
            dsSoRev.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    Public Function m02QUote_GetSoMaxSubRevision(ByVal pSoNumber As String) As Integer
        m02QUote_GetSoMaxSubRevision = 0
        Try
            Dim dsSoRev As DataSet = cls00Connection.getDataSet("SELECT Max(SubRevision) As MaxSubRevision FROM M02QuoteDET_REV WHERE SoNumber='" & cls00Regional.String_Filter(pSoNumber) & "'")
            If RowCount(dsSoRev) > 0 Then
                m02QUote_GetSoMaxSubRevision = Val(GetDsValue(dsSoRev, "MaxSubRevision"))
            End If
            dsSoRev.Clear()
            dsSoRev.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function m02Quote_SoDetRevExists(ByVal pRefSqlCode As Integer) As Boolean
        m02Quote_SoDetRevExists = False
        Try
            Dim dsSoRev As DataSet = cls00Connection.getDataSet("SELECT * FROM M02QuoteDET_REV WHERE RefSqlCode=" & pRefSqlCode)
            If RowCount(dsSoRev) > 0 Then
                m02Quote_SoDetRevExists = True
            End If
            dsSoRev.Clear()
            dsSoRev.Dispose()
        Catch ex As Exception
            MsgBox("<z02So.m02So_PoDetRevExists>" & ex.Message)
        End Try
    End Function

    Public Function pDefaultLedgerCodeZAssetSales(ByVal pRefType As String, ByRef pLedgerCode As String, ByRef pSubLedgerCode As String) As Boolean
        pDefaultLedgerCodeZAssetSales = False
        Try
            If pRefType.Trim = "" Then Exit Function

            pLedgerCode = ""
            pSubLedgerCode = ""

            Dim dsTemp, dsGroup As New DataSet
            dsGroup = Nothing

            dsTemp = cls00Connection.getDataSet("select LedgercodeSales, subLedgercodeSales from m09AssetAccountInfo where RentItemID=N'" & cls00Regional.String_Filter(pRefType) & "'")
            If RowCount(dsTemp) > 0 Then
                If GetDsValue(dsTemp, "LedgercodeSales").Trim <> "" Then
                    pLedgerCode = GetDsValue(dsTemp, "LedgercodeSales")
                    pSubLedgerCode = GetDsValue(dsTemp, "subLedgercodeSales")
                    Return True
                End If
            End If

            dsTemp.Clear()
            dsTemp = cls00Connection.getDataSet("select ItemGroup from m21RentalItems where RentItemID=N'" & cls00Regional.String_Filter(pRefType) & "'")
            If RowCount(dsTemp) > 0 Then
                If GetDsValue(dsTemp, "ItemGroup").Trim <> "" Then
                    dsGroup = cls00Connection.getDataSet("select * from m09AssetGrp where AssetGrp=N'" & cls00Regional.String_Filter(GetDsValue(dsTemp, "ItemGroup")) & "'")
                End If
            End If

            If Not dsGroup Is Nothing Then
                If RowCount(dsGroup) > 0 Then
                    If GetDsValue(dsGroup, "SalesLedgerCode").Trim <> "" Then
                        pLedgerCode = GetDsValue(dsGroup, "SalesLedgerCode")
                        pSubLedgerCode = GetDsValue(dsTemp, "SalesSubLedgerCode")
                        Return True
                    End If
                End If
            End If
            If pLedgerCode.Trim = "" Then
                pLedgerCode = vppLedgerZAssetSales
                pSubLedgerCode = vppSubLedgerZAssetSales
            End If

            pDefaultLedgerCodeZAssetSales = True
        Catch ex As Exception
            Throw New Exception("<z02Accounts.pDefaultLedgerCodeZAssetSales> " & ex.Message)
        End Try
    End Function

    Public Function pDefaultLedgerCodeZAssetPurchase(ByVal pRefType As String, ByRef pLedgerCode As String, ByRef pSubLedgerCode As String) As Boolean
        pDefaultLedgerCodeZAssetPurchase = False
        Try
            If pRefType.Trim = "" Then Exit Function

            pLedgerCode = ""
            pSubLedgerCode = ""

            Dim dsTemp, dsGroup As New DataSet
            dsGroup = Nothing

            dsTemp = cls00Connection.getDataSet("select LedgercodePurchase, subLedgercodePurchase from m09AssetAccountInfo where RentItemID=N'" & cls00Regional.String_Filter(pRefType) & "'")
            If RowCount(dsTemp) > 0 Then
                If GetDsValue(dsTemp, "LedgercodePurchase").Trim <> "" Then
                    pLedgerCode = GetDsValue(dsTemp, "LedgercodePurchase")
                    pSubLedgerCode = GetDsValue(dsTemp, "subLedgercodePurchase")
                    Return True
                End If
            End If

            dsTemp.Clear()
            dsTemp = cls00Connection.getDataSet("select ItemGroup from m21RentalItems where RentItemID=N'" & cls00Regional.String_Filter(pRefType) & "'")
            If RowCount(dsTemp) > 0 Then
                If GetDsValue(dsTemp, "ItemGroup").Trim <> "" Then
                    dsGroup = cls00Connection.getDataSet("select * from m09AssetGrp where AssetGrp=N'" & cls00Regional.String_Filter(GetDsValue(dsTemp, "ItemGroup")) & "'")
                End If
            End If

            If Not dsGroup Is Nothing Then
                If RowCount(dsGroup) > 0 Then
                    If GetDsValue(dsGroup, "PurchaseLedgerCode").Trim <> "" Then
                        pLedgerCode = GetDsValue(dsGroup, "PurchaseLedgerCode")
                        pSubLedgerCode = GetDsValue(dsTemp, "PurchaseSubLedgerCode")
                        Return True
                    End If
                End If
            End If
            If pLedgerCode.Trim = "" Then
                pLedgerCode = vppLedgerZAssetPurchase
                pSubLedgerCode = vppSubLedgerZAssetPurchase
            End If

            pDefaultLedgerCodeZAssetPurchase = True

        Catch ex As Exception
            Throw New Exception("<z02Accounts.pDefaultLedgerCodeZAssetPurchase> " & ex.Message)
        End Try
    End Function

#Region "BANK"

    Public Sub Bank_GetUnpresentValue(ByVal bankID As String, ByVal asPerPeriod As String,
                                      ByRef recvAmt As Decimal, ByRef payvAmt As Decimal)

        recvAmt = 0
        payvAmt = 0

        Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT SUM(DebitAmount - CreditAmount) As Bal, Module, Action FROM m02BankTransaction
                                                             WHERE BankID='" & cls00Regional.String_Filter(bankID) & "' And CalendarPeriod<='" & asPerPeriod & "'
                                                             And ((Reconcile='C' And StatementPeriod>'" & asPerPeriod & "') Or Reconcile<>'C')
                                                             GROUP BY Module, Action")
            For i = 0 To RowCount(dsTmp) - 1
                Select Case GetDsValue(dsTmp, "Module", i)
                    Case "PAYV"
                        payvAmt += Val(GetDsValue(dsTmp, "Bal", i))
                    Case "RECV"
                        recvAmt += Val(GetDsValue(dsTmp, "Bal", i))
                    Case "DIRE"
                        Select Case GetDsValue(dsTmp, "Action", i)
                            Case "P"
                                payvAmt += Val(GetDsValue(dsTmp, "Bal", i))
                            Case "R"
                                recvAmt += Val(GetDsValue(dsTmp, "Bal", i))
                        End Select
                End Select
            Next
        End Using
    End Sub

#End Region

End Class
