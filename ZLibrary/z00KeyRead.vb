Option Explicit On

Imports System.Data.SqlClient

Public Class z00KeyRead

    Public Function Login_Server(ByVal pCompanyNo As String, ByRef pDrZSoft As SqlDataReader) As Boolean
        Login_Server = False

        Try
            Dim strZCode As String, strSql As String, conn As New SqlConnection
            
            Dim strCompanyNo = "", strCompanyName = "", strMainApps = "", strNoUsers = "", strZADatabase = "", _
                strServerName = "", strSqlLoginId = "", strSqlLoginPwd = "", strZWDatabaseMain = "", _
                strZWDatabaseSupport = ""
            Dim strApp01 = "", strApp02 = "", strApp03 = "", _
                strApp04 = "", strApp05 = "", strApp06 = "", strApp07 = "", strApp08 = "", strApp09 = "", strApp10 = "", _
                strApp11 = "", strApp12 = "", strApp13 = "", strApp14 = "", strApp15 = "", strApp16 = "", strApp17 = "", _
                strApp18 = "", strApp19 = "", strApp20 = "", strApp21 = "", strApp22 = "", strApp23 = "", strApp24 = "", _
                strApp25 = "", strApp26 = "", strApp27 = "", strApp28 = "", strApp29 = "", strApp30 = ""

            Call cls00Connection.SqlConnect(conn, vpConnStr) ' Establish the connection based on the Connection String

            If pCompanyNo = "" Or pCompanyNo = "0" Then
                strSql = "SELECT * FROM ZSoft ORDER BY CompanyNo "
            Else
                strSql = "SELECT * FROM ZSoft WHERE CompanyNo = '" & pCompanyNo & "' "
            End If

            pDrZSoft = cls00Connection.getDataReader(strSql, conn)
            If pDrZSoft Is Nothing Then Exit Function
            If pDrZSoft.HasRows = False Then Exit Function

            ' Retrieve the Company Information for validation
            strCompanyNo = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("CompanyNo")).ToString
            strCompanyName = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("CompanyName")).ToString
            strMainApps = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("MainApps")).ToString
            strNoUsers = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("NoUsers")).ToString
            strZADatabase = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZADatabase")).ToString
            strZWDatabaseMain = cls00Regional.Nothing_toString(pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZWDatabaseMain")))
            strZWDatabaseSupport = cls00Regional.Nothing_toString(pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZWDatabaseSupport")))
            strServerName = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ServerName")).ToString
            strSqlLoginId = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("SQLLoginID")).ToString
            strSqlLoginPwd = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("SQLLoginPWD")).ToString

            strApp01 = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZNApp01")).ToString
            strApp02 = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZNApp02")).ToString
            strApp03 = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZNApp03")).ToString
            strApp04 = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZNApp04")).ToString
            strApp05 = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZNApp05")).ToString
            strApp06 = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZNApp06")).ToString
            strApp07 = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZNApp07")).ToString
            strApp08 = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZNApp08")).ToString
            strApp09 = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZNApp09")).ToString
            strApp10 = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZNApp10")).ToString
            strApp11 = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZNApp11")).ToString
            strApp12 = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZNApp12")).ToString
            strApp13 = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZNApp13")).ToString
            strApp14 = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZNApp14")).ToString
            strApp15 = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZNApp15")).ToString
            strApp16 = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZNApp16")).ToString
            strApp17 = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZNApp17")).ToString
            strApp18 = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZNApp18")).ToString
            strApp19 = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZNApp19")).ToString
            strApp21 = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZNApp21")).ToString
            strApp22 = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZNApp22")).ToString
            strApp23 = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZNApp23")).ToString
            strApp24 = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZNApp24")).ToString
            strApp25 = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZNApp25")).ToString
            strApp26 = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZNApp26")).ToString
            strApp29 = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZNApp29")).ToString
            strApp30 = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZNApp30")).ToString

            ' Get the ZSoft module setup in encoding format
            strZCode = ZSoftKeyNumber(strCompanyNo, strCompanyName, strMainApps, strNoUsers, strZADatabase, _
                                      strServerName, strSqlLoginId, strSqlLoginPwd, strApp01, strApp02, strApp03, _
                                      strApp04, strApp05, strApp06, strApp07, strApp08, strApp09, strApp10, strApp11, _
                                      strApp12, strApp13, strApp14, strApp15, strApp16, strApp17, strApp18, strApp19, _
                                      strApp21, strApp22, strApp23, strApp24, strApp25, strApp26, strApp29, strApp30)

            vpSqlServer = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ServerName")).ToString
            vpSqlDatabase = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZADatabase")).ToString
            vpSqlDatabaseZW = cls00Regional.Nothing_toString(pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZWDatabaseMain")))
            vpSqlDatabaseZW88 = cls00Regional.Nothing_toString(pDrZSoft.GetValue(pDrZSoft.GetOrdinal("ZWDatabaseSupport")))
            vpSqlDatabaseZWRep = "VHPREP"
            vpSqlLoginId = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("SQLLoginID")).ToString
            vpSqlPassword = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("SQLLoginPWD")).ToString
            vpModUsers = Val(pDrZSoft.GetValue(pDrZSoft.GetOrdinal("NoUsers"))).ToString

            cls00Connection.setConnStr(vpSqlServer, vpSqlDatabase, vpSqlLoginId, vpSqlPassword)
            cls00Connection.setConnStrZW(vpSqlServer, vpSqlDatabaseZW, vpSqlDatabaseZW88, vpSqlDatabaseZWRep, vpSqlLoginId, vpSqlPassword)
            Try
                vpLinkCompany = pDrZSoft.GetValue(pDrZSoft.GetOrdinal("LinkCompany")).ToString
            Catch ex As Exception
            End Try

            Login_Server = True
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Function

    Public Function ZSoftKeyNumber(Optional ByVal A1 As String = "", Optional ByVal A2 As String = "", _
      Optional ByVal B1 As String = "", Optional ByVal B2 As String = "", Optional ByVal B3 As String = "", Optional ByVal B4 As String = "", Optional ByVal B5 As String = "", Optional ByVal B6 As String = "", _
      Optional ByVal C1 As String = "", Optional ByVal C2 As String = "", Optional ByVal C3 As String = "", Optional ByVal C4 As String = "", Optional ByVal C5 As String = "", Optional ByVal C6 As String = "", _
      Optional ByVal C7 As String = "", Optional ByVal C8 As String = "", Optional ByVal C9 As String = "", Optional ByVal C10 As String = "", Optional ByVal C11 As String = "", Optional ByVal C12 As String = "", _
      Optional ByVal C13 As String = "", Optional ByVal C14 As String = "", Optional ByVal C15 As String = "", Optional ByVal C16 As String = "", Optional ByVal C17 As String = "", Optional ByVal C18 As String = "", _
      Optional ByVal C19 As String = "", Optional ByVal C21 As String = "", Optional ByVal C22 As String = "", Optional ByVal C23 As String = "", Optional ByVal C24 As String = "", Optional ByVal c25 As String = "", _
      Optional ByVal C26 As String = "", Optional ByVal C29 As String = "", Optional ByVal C30 As String = "") As Double

        ZSoftKeyNumber = 3 * AscNo(A1) * AscNo(A2)

        ZSoftKeyNumber = ZSoftKeyNumber + 2 * (AscNo(B1) * 10 + AscNo(B2) * 9 _
                        + AscNo(B3) * 8 + AscNo(B4) * 7 + AscNo(B5) * 6 + AscNo(B6) * 5)

        ZSoftKeyNumber = ZSoftKeyNumber + AscNo(C1) + AscNo(C2) * 2 + AscNo(C3) * 3 _
                        + AscNo(C4) * 4 + AscNo(C5) * 5 + AscNo(C6) * 6 + AscNo(C7) * 7 _
                        + AscNo(C8) * 8 + AscNo(C9) * 9 + AscNo(C10) * 10 + AscNo(C11) * 11 _
                        + AscNo(C12) * 12 + AscNo(C13) * 13 + AscNo(C14) * 14 + AscNo(C15) * 15 _
                        + AscNo(C16) * 16 + AscNo(C17) * 17 + AscNo(C18) * 18 + AscNo(C19) * 19 _
                        + AscNo(C21) * 21 + AscNo(C22) * 22 + AscNo(C23) * 23 + AscNo(C24) * 24 _
                        + AscNo(c25) * 25 + AscNo(C26) * 26 + AscNo(C29) * 29 + AscNo(C30) * 30
    End Function

    Private Function AscNo(ByVal pStr As String) As Double
        Dim i, intLen As Integer

        intLen = Len(pStr)
        AscNo = 0

        For i = 1 To intLen
            AscNo = AscNo + Asc(Mid(pStr, i, 1))
        Next i
    End Function

    Public Sub Modules(ByVal pDrZSoft As SqlDataReader)
        With pDrZSoft
            Try
                vpModUsers = GetDrValue(pDrZSoft, "NoUsers")
                vpCompanyNo = GetDrValue(pDrZSoft, "CompanyNo")
                vpKioskCompanyID = GetDrValue(pDrZSoft, "KioskCompanyID")
                vpAppCompID = GetDrValue(pDrZSoft, "AppCompID")
                vpCompanyName = GetDrValue(pDrZSoft, "CompanyName")
                vppCompanyName = GetDrValue(pDrZSoft, "CompanyName")
                vppEntryVersion = GetDrValue(pDrZSoft, "EntryVersion")
                vppLiteVersion = GetDrValue(pDrZSoft, "LiteVersion")
                vppPremiumVersion = GetDrValue(pDrZSoft, "PremiumVersion")
                vpCompanyType = GetDrValue(pDrZSoft, "CompanyType")
                vpMainCompNo = GetDrValue(pDrZSoft, "MainCompNo")

                ' 01 Z-SETUP
                ' ===========
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp01")) <> "" Then
                    vpMod0101 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 1, 1) = "Y")
                    vpMod0102 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 2, 1) = "Y")    ' Appointment
                    vpMod0103 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 3, 1) = "Y")    ' City
                    vpMod0104 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 4, 1) = "Y")    ' Citizenship
                    vpMod0105 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 5, 1) = "Y")    ' Country
                    vpMod0106 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 6, 1) = "Y")    ' Currency
                    vpMod0107 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 7, 1) = "Y")    ' Department
                    vpMod0108 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 8, 1) = "Y")    ' Industry
                    vpMod0109 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 9, 1) = "Y")    ' Location
                    vpMod0110 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 10, 1) = "Y")   ' Profession
                    vpMod0111 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 11, 1) = "Y")   ' Race
                    vpMod0112 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 12, 1) = "Y")   ' State
                    vpMod0113 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 13, 1) = "Y")   ' Status
                    vpMod0114 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 14, 1) = "Y")   ' Task Type
                    vpMod0115 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 15, 1) = "Y")   ' Classification
                    vpMod0116 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 16, 1) = "Y")   ' Settlement Type
                    vpMod0117 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 17, 1) = "Y")   ' Report Format
                    vpMod0118 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 18, 1) = "Y")   ' Unit Ms
                    vpMod0119 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 19, 1) = "Y")   ' Group Ledger Code
                    '[/CHRISTIAN] 20130424 ST201304-000134
                    vpMod0120 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 20, 1) = "Y")   ' Certification Master
                    vpMod0121 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 21, 1) = "Y")   ' Company Group
                    vpMod0122 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 22, 1) = "Y")   ' Contract Type Master
                    vpMod0123 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 23, 1) = "Y")   ' Cost Type Master
                    vpMod0124 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 24, 1) = "Y")   ' Inco Term
                    vpMod0125 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 25, 1) = "Y")   ' Location Group
                    vpMod0126 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 26, 1) = "Y")   ' Notes Template
                    vpMod0127 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 27, 1) = "Y")   ' Purpose
                    vpMod0128 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 28, 1) = "Y")   ' Sales Group
                    vpMod0129 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 29, 1) = "Y")   ' Tax Type
                    vpMod0130 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 30, 1) = "Y")   ' Terms
                    vpMod0131 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 31, 1) = "Y")   ' Catalog / Material
                    vpMod0132 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 32, 1) = "Y")   ' Work Pass Type
                    vpMod0133 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 33, 1) = "Y")   ' Email Setup
                    vpMod0134 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 34, 1) = "Y")   ' GPS Label Setup

                    '[CHRISTIAN/] 20130424 ST201304-000134

                    vpMod0135 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 35, 1) = "Y")  'SMS Staff OTP

                    vpMod0136 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 36, 1) = "Y")  'ZSOFT Calendar
                    vpMod0137 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 37, 1) = "Y")  'Default Address From Web
                    vpMod0138 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 38, 1) = "Y")  'MAIN And SUB Company Share Information
                    vpMod0139 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 39, 1) = "Y")  'Material Catalog
                    vpMod0140 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 40, 1) = "Y")  'SMS Template
                    vpMod0141 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 41, 1) = "Y")  'Go GL Description
                    vpMod0142 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 42, 1) = "Y")  'Promotion
                    vpMod0143 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 43, 1) = "Y")  'Push Notification Template
                    vpMod0144 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 44, 1) = "Y")  'Language
                    vpMod0145 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 45, 1) = "Y")  'Bulk Copy Mapping
                    vpMod0146 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 46, 1) = "Y")  'Kiosk Location Setup
                    vpMod0147 = (Mid(GetDrValue(pDrZSoft, "ZNApp01"), 47, 1) = "Y")  'App Report Template
                End If

                ' 02 Z-ACCOUNTS
                ' ==============
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp02")) <> "" Then
                    vpMod0201 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 1, 1) = "Y")
                    vpMod0202 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 2, 1) = "Y")    ' Bank
                    vpMod0203 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 3, 1) = "Y")    ' Journal
                    vpMod0204 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 4, 1) = "Y")    ' Payable
                    vpMod0205 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 5, 1) = "Y")    ' Payment Voucher
                    vpMod0206 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 6, 1) = "Y")    ' Receipt Voucher
                    vpMod0207 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 7, 1) = "Y")    ' Sales / Billing
                    vpMod0208 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 8, 1) = "Y")    ' General Ledger Type
                    vpMod0209 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 9, 1) = "Y")    ' Chart Of Accounts
                    vpMod0210 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 10, 1) = "Y")   ' Reference Monitor
                    vpMod0211 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 11, 1) = "Y")   ' Currency Rate
                    vpMod0212 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 12, 1) = "Y")   ' Period
                    vpMod0213 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 13, 1) = "Y")   ' Accounting Report
                    vpMod0214 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 14, 1) = "Y")   ' GL Batch Processing
                    vpMod0215 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 15, 1) = "Y")   ' Period Balance
                    vpMod0216 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 16, 1) = "Y")   ' Trust Receipt
                    vpMod0217 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 17, 1) = "Y")   ' Bank Transaction - Ammend
                    vpMod0218 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 18, 1) = "Y")   ' Purchase Order
                    vpMod0219 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 19, 1) = "Y")
                    vpMod0220 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 20, 1) = "Y")   ' Mass GO / UNGO
                    vpMod0221 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 21, 1) = "Y")   ' Mass Update / Reverse
                    vpMod0222 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 22, 1) = "Y")   ' Mass Bank / UnBank
                    vpMod0223 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 23, 1) = "Y")   ' Account Close
                    vpMod0224 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 24, 1) = "Y")   ' Rental Purchase Order
                    vpMod0225 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 25, 1) = "Y")   ' Account Re-open
                    vpMod0226 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 26, 1) = "Y")
                    vpMod0227 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 27, 1) = "Y")   ' Purchase Requisition
                    vpMod0307 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 28, 1) = "Y")   ' Contra Module
                    vpMod0229 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 29, 1) = "Y")   ' Sales Order
                    vpMod0230 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 30, 1) = "Y")   ' Client Account Period Processing
                    vpMod0231 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 31, 1) = "Y")   ' Process Late Charges for Sales Invoice
                    vpMod0232 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 32, 1) = "Y")   ' Recuring Module
                    vpMod0233 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 33, 1) = "Y")   ' Add Consolidate Invoice 
                    vpMod0234 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 34, 1) = "Y")   ' Exclude Invoice From PO Planner '[CHRISTIAN] 20130924 ST201308-000186
                    vpMod0235 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 35, 1) = "Y")   ' Group Function
                    vpMod0236 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 36, 1) = "Y")   ' Convert Consldt Inv.
                    vpMod0237 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 37, 1) = "Y")   ' PO Det STCK Import SO
                    vpMod0238 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 38, 1) = "Y")   ' Assign Vendor on Sales Order
                    vpMod0239 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 39, 1) = "Y")   'E-Document - Bank Module
                    vpMod0240 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 40, 1) = "Y")    'E-Document - Receipt Voucher
                    vpMod0241 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 41, 1) = "Y")   'E-Document - Payment Voucher
                    vpMod0242 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 42, 1) = "Y")    'E-Document - Sales Invoice
                    vpMod0243 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 43, 1) = "Y")    'E-Document - Payable Invoice
                    vpMod0244 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 44, 1) = "Y")   'E-Document - Journal Voucher
                    vpMod0245 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 45, 1) = "Y")   'E-Document - Purchase Requisition
                    vpMod0246 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 46, 1) = "Y")   'E-Document - Purchase Order

                    vpMod0247 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 47, 1) = "Y")   'E-Approval Payment Voucher
                    vpMod0248 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 48, 1) = "Y")   'E-Approval Payable Invoice
                    vpMod0249 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 49, 1) = "Y")   'E-Approval Purchase Order
                    vpMod0250 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 50, 1) = "Y")   'E-Approval Purchase Requisition
                    vpMod0251 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 51, 1) = "Y")   'E-Approval Sales Invoice
                    vpMod0252 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 52, 1) = "Y")   'E-Approval Receipt Voucher
                    vpMod0253 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 53, 1) = "Y")   'Quotation
                    vpMod0254 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 54, 1) = "Y")   'Sales - Debtor Statement
                    vpMod0255 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 55, 1) = "Y")   'Sales - Debtor Statement
                    vpMod0256 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 56, 1) = "Y")   'Payable MES
                    vpMod0257 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 57, 1) = "Y")   'Bank Recon - Auto
                    vpMod0258 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 58, 1) = "Y")   ' Cash Flow Module
                    vpMod0259 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 59, 1) = "Y")   ' Accounting Module Setup
                    vpMod0260 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 60, 1) = "Y")   ' Auto Credit Note Offset
                    vpMod0261 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 61, 1) = "Y")   ' E-Approval Bank Recon
                    vpMod0262 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 62, 1) = "Y")   ' Revaluation O/S Invoice
                    vpMod0263 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 63, 1) = "Y")   ' Deposit
                    vpMod0264 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 64, 1) = "Y")   ' Assign Multi Vendor on Sales Order
                    vpMod0265 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 65, 1) = "Y")   ' Process Period with Sub Ledger
                    vpMod0266 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 66, 1) = "Y")   ' Profit And Loss by Ledger Group
                    vpMod0267 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 67, 1) = "Y")   ' Utility Billing
                    vpMod0268 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 68, 1) = "Y")   ' SO Matching PO
                    vpMod0269 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 69, 1) = "Y")   ' Multi Level Discount
                    vpMod0270 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 70, 1) = "Y")   ' Discount Notes
                    vpMod0271 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 71, 1) = "Y")   ' Credit Note
                    vpMod0272 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 72, 1) = "Y")   ' Payable / Vendor Credit Note
                    vpMod0273 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 73, 1) = "Y")   ' E-Document - Sales Order
                    vpMod0274 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 74, 1) = "Y")   ' E-Document - Quotation
                    vpMod0275 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 75, 1) = "Y")   ' Foreign Tax Curr
                    vpMod0276 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 76, 1) = "Y")   ' Invoice More Format
                    vpMod0277 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 77, 1) = "Y")   ' Sales Invoice - Quick Entry
                    vpMod0278 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 78, 1) = "Y")   ' Trade Line
                    If vpMod0264 Then vpMod0238 = False
                    vpMod0279 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 79, 1) = "Y")   ' Sales Invoice Email
                    vpMod0280 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 80, 1) = "Y")   ' Statement Email
                    vpMod0281 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 81, 1) = "Y")   ' Internal Branch
                    vpMod0282 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 82, 1) = "Y")   ' PO Email on F7-Print
                    vpMod0283 = (Mid(GetDrValue(pDrZSoft, "ZNApp02"), 83, 1) = "Y")   ' Automotive Report
                End If

                ' 03 Z-CONTACT
                ' =============
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp03")) <> "" Then
                    vpMod0301 = (Mid(GetDrValue(pDrZSoft, "ZNApp03"), 1, 1) = "Y")
                    vpMod0302 = (Mid(GetDrValue(pDrZSoft, "ZNApp03"), 2, 1) = "Y")     ' Company
                    vpMod0303 = (Mid(GetDrValue(pDrZSoft, "ZNApp03"), 3, 1) = "Y")     ' Person
                    vpMod0304 = (Mid(GetDrValue(pDrZSoft, "ZNApp03"), 4, 1) = "Y")     ' Staff
                    vpMod0305 = (Mid(GetDrValue(pDrZSoft, "ZNApp03"), 5, 1) = "Y")     ' Mobile Access
                    vpMod0306 = (Mid(GetDrValue(pDrZSoft, "ZNApp03"), 6, 1) = "Y")     ' Web Access
                    vpMod0308 = (Mid(GetDrValue(pDrZSoft, "ZNApp03"), 7, 1) = "Y")     ' Staff - Google Calendar Access [jiancheng] 20130713 ST201307-077
                    vpMod0309 = (Mid(GetDrValue(pDrZSoft, "ZNApp03"), 8, 1) = "Y")     'Auto Generate Contact ID
                    vpMod0310 = (Mid(GetDrValue(pDrZSoft, "ZNApp03"), 9, 1) = "Y")     ' E-Document - Employee File
                    vpMod0311 = (Mid(GetDrValue(pDrZSoft, "ZNApp03"), 10, 1) = "Y")     ' E-Document - Company
                    vpMod0312 = (Mid(GetDrValue(pDrZSoft, "ZNApp03"), 11, 1) = "Y")     ' E-Document - Person
                    vpMod0313 = (Mid(GetDrValue(pDrZSoft, "ZNApp03"), 12, 1) = "Y")     ' Contact Delivery Address
                    vpMod0314 = (Mid(GetDrValue(pDrZSoft, "ZNApp03"), 13, 1) = "Y")     ' Staff - Branch Authorise Access
                    vpMod0315 = (Mid(GetDrValue(pDrZSoft, "ZNApp03"), 14, 1) = "Y")     ' Contacts Module Setup
                End If

                ' 04 Z-LIBRARY
                ' =============
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp04")) <> "" Then
                    vpMod0401 = (Mid(GetDrValue(pDrZSoft, "ZNApp04"), 1, 1) = "Y")
                    vpMod0402 = (Mid(GetDrValue(pDrZSoft, "ZNApp04"), 2, 1) = "Y")     ' Book
                    vpMod0403 = (Mid(GetDrValue(pDrZSoft, "ZNApp04"), 3, 1) = "Y")     ' Classification
                    vpMod0404 = (Mid(GetDrValue(pDrZSoft, "ZNApp04"), 4, 1) = "Y")     ' Location
                End If

                ' 05 Z-WHEELS
                ' ============
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp05")) <> "" Then
                    vpMod0501 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 1, 1) = "Y")
                    vpMod0502 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 2, 1) = "Y")      ' Z-HP
                    vpMod0503 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 3, 1) = "Y")      ' Z-VT
                    vpMod0504 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 4, 1) = "Y")      ' Z-MI

                    vpMod0505 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 5, 1) = "Y")
                    vpMod0506 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 6, 1) = "Y")
                    vpMod0507 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 7, 1) = "Y")
                    vpMod0508 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 8, 1) = "Y")
                    vpMod0509 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 9, 1) = "Y")
                    vpMod0510 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 10, 1) = "Y")
                    vpMod0511 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 11, 1) = "Y")
                    vpMod0512 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 12, 1) = "Y")
                    vpMod0513 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 13, 1) = "Y")
                    vpMod0514 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 14, 1) = "Y")
                    vpMod0515 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 15, 1) = "Y")
                    vpMod0516 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 16, 1) = "Y")
                    vpMod0517 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 17, 1) = "Y")
                    vpMod0518 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 18, 1) = "Y")
                    vpMod0519 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 19, 1) = "Y")
                    vpMod0520 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 20, 1) = "Y")
                    vpMod0521 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 21, 1) = "Y")
                    vpMod0522 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 22, 1) = "Y")
                    vpMod0523 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 23, 1) = "Y")
                    vpMod0524 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 24, 1) = "Y")
                    vpMod0525 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 25, 1) = "Y")
                    vpMod0526 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 26, 1) = "Y") 'HP AGENCY
                    vpMod0527 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 27, 1) = "Y") 'FLOOR LOAN ACCESS
                    vpMod0528 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 28, 1) = "Y") 'LETTER OF UNDERTAKING
                    vpMod0529 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 29, 1) = "Y") 'VEHICLE SUBCLASS FILE
                    vpMod0530 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 30, 1) = "Y") 'SALES/PURCHASE TEMPLATE MASTER
                    vpMod0531 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 31, 1) = "Y") 'Cash Flow Analysis
                    vpMod0532 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 32, 1) = "Y") 'ZWheels Company Setup
                    vpMod0533 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 33, 1) = "Y") 'Multi Purchase Master
                    vpMod0534 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 34, 1) = "Y") 'Money Leading
                    '[/CHRISTIAN] 20130408 ST201304-000054
                    vpMod0535 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 35, 1) = "Y") 'Floor Loan In
                    vpMod0536 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 36, 1) = "Y") 'Floor Loan Out
                    vpMod0537 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 37, 1) = "Y") 'Floor Loan Operation Performance
                    vpMod0538 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 38, 1) = "Y") 'Floor Loan Operation Reports
                    '[CHRISTIAN/] 20130408 ST201304-000054
                    vpMod0539 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 39, 1) = "Y")
                    vpMod0540 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 40, 1) = "Y")
                    vpMod0541 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 41, 1) = "Y")
                    vpMod0542 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 42, 1) = "Y")
                    vpMod0543 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 43, 1) = "Y")
                    vpMod0544 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 44, 1) = "Y")
                    vpMod0545 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 45, 1) = "Y")
                    vpMod0546 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 46, 1) = "Y")
                    vpMod0547 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 47, 1) = "Y")
                    vpMod0548 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 48, 1) = "Y")
                    vpMod0549 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 49, 1) = "Y")
                    vpMod0550 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 50, 1) = "Y")
                    vpMod0551 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 51, 1) = "Y")
                    vpMod0552 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 52, 1) = "Y")
                    vpMod0553 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 53, 1) = "Y")
                    vpMod0554 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 54, 1) = "Y")
                    vpMod0555 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 55, 1) = "Y")
                    vpMod0556 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 56, 1) = "Y")
                    vpMod0557 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 57, 1) = "Y")
                    vpMod0558 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 58, 1) = "Y")
                    vpMod0559 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 59, 1) = "Y")
                    vpMod0560 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 60, 1) = "Y")
                    vpMod0561 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 61, 1) = "Y")
                    vpMod0562 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 62, 1) = "Y")
                    vpMod0563 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 63, 1) = "Y")
                    vpMod0564 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 64, 1) = "Y")
                    vpMod0565 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 65, 1) = "Y")
                    vpMod0566 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 66, 1) = "Y")
                    vpMod0567 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 67, 1) = "Y")
                    vpMod0568 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 68, 1) = "Y") '[RAGU] 20130607 ST201306-000004
                    vpMod0569 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 69, 1) = "Y")
                    vpMod0570 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 70, 1) = "Y") '[jiancheng] 20130910 ST201309-073
                    vpMod0571 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 71, 1) = "Y") '[Jackson] 20131211 ST201311-176
                    vpMod0572 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 72, 1) = "Y")  ' HP Export Data  '[jiancheng] 20140107 ST201401-014
                    vpMod0573 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 73, 1) = "Y")   'Generae PA from AP
                    vpMod0574 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 74, 1) = "Y")   'COE BIDDING
                    vpMod0575 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 75, 1) = "Y")   'Additional Interest Redemption

                    vpMod0576 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 76, 1) = "Y")  'E-Document - Setup Hirer Master
                    vpMod0577 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 77, 1) = "Y")  'E-Document - Setup Vehicle Info Master
                    vpMod0578 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 78, 1) = "Y")   'E-Document - ZHP Hire Purchase Contract
                    vpMod0579 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 79, 1) = "Y")   'E-Document - ZVT Sales Agreement
                    vpMod0580 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 80, 1) = "Y")  'E-Document - ZVT Purchase Agreement
                    vpMod0581 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 81, 1) = "Y")  'E-Document - ZVT Sales Order
                    vpMod0582 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 82, 1) = "Y")  'E-Document - ZMI Insurance Document Master
                    vpMod0583 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 83, 1) = "Y")  'Post GM GST to Account
                    vpMod0584 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 84, 1) = "Y")  'E-Document - ZMI Insurance Quotation Master
                    vpMod0585 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 85, 1) = "Y")  'ZVT - Parallet Import
                    vpMod0586 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 86, 1) = "Y")  'ZVT - Recall Module
                    vpMod0587 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 87, 1) = "Y")  'Z-VT  - Open Vehicle Module(List Mode)
                    vpMod0588 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 88, 1) = "Y")  'E-Approval - ZVT Sales Order
                    vpMod0589 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 89, 1) = "Y")  'Auto Extract Information
                    vpMod0590 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 90, 1) = "Y")  'Z-GD Vehicle Check List Master
                    vpMod0591 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 91, 1) = "Y")  'Direct Payment
                    vpMod0592 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 92, 1) = "Y")  'Z-HP Import DBS Giro Installment
                    vpMod0593 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 93, 1) = "Y")  'COE Bidding
                    vpMod0594 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 94, 1) = "Y")  'Z-FD
                    vpMod0595 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 95, 1) = "Y")  'Z-FD Facility Master
                    vpMod0596 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 96, 1) = "Y")  'Z-FD Facility DrawDown Master
                    vpMod0597 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 97, 1) = "Y")  'Z-FD DrawDown Vehicle Details
                    vpMod0598 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 98, 1) = "Y")  'Z-FD Financial Transactions
                    vpMod0599 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 99, 1) = "Y")  'Z-FD Facility Type
                    vpMod05100 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 100, 1) = "Y")  'Floor Report - Risk Management
                    vpMod05101 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 101, 1) = "Y")  'Floor Report - Sales Performance
                    vpMod05102 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 102, 1) = "Y")  'HP Comm Amortization
                    vpMod05103 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 103, 1) = "Y")  'ZVT - Generate Sales Journal for Gross Margin
                    vpMod05104 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 104, 1) = "Y")  'ZVT - Test Driver
                    vpMod05105 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 105, 1) = "Y")  'Z-FT Import From Auto Bid
                    vpMod05106 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 106, 1) = "Y")  'Propell Setup
                    vpMod05107 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 107, 1) = "Y")  'Customer Watch List
                    vpMod05108 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 108, 1) = "Y")  'Z-HP Import UOB Giro Installment
                    vpMod05109 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 109, 1) = "Y")  'Z-HP Import OCBC Giro Installment
                    vpMod05110 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 110, 1) = "Y")  'Post Dated Cheque
                    vpMod05111 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 111, 1) = "Y")  'Z-HP Export UOB Giro Installment
                    vpMod05112 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 112, 1) = "Y")  'Z-HP Export OCBC Giro Installment
                    vpMod05113 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 113, 1) = "Y")  'Z-GD Warranty Terms
                    vpMod05114 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 114, 1) = "Y")  'Z-LU E-Document
                    vpMod05115 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 115, 1) = "Y")  'Z-HP Estimated Income Report
                    vpMod05116 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 116, 1) = "Y")  'ZVT - Convert To Rental Item
                    vpMod05117 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 117, 1) = "Y")  'ZGD - Vehicle Registration Fees
                    vpMod05118 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 118, 1) = "Y")  'ZGD - Vehicle ARF Rebate
                    vpMod05119 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 119, 1) = "Y")  'ZHP - Export DBS Diro Installment
                    vpMod05120 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 120, 1) = "Y")  'ZHP - DBS Giro Result File
                    vpMod05121 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 121, 1) = "Y")  'ZHP - HP Intalment Overpaid
                    vpMod05122 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 122, 1) = "Y")  'Hp Application Master
                    vpMod05123 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 123, 1) = "Y")  'E-DOCUMENT For VT Movment Log
                    vpMod05124 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 124, 1) = "Y")  'E-DOCUMENT For ZFL Floor IN
                    vpMod05125 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 125, 1) = "Y")  'E-DOCUMENT For ZFL Floor OUT
                    vpMod05126 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 126, 1) = "Y")  'E-DOCUMENT For ZWDSSB
                    vpMod05127 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 127, 1) = "Y")  'Z-VT To-Do-List
                    vpMod05128 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 128, 1) = "Y")  'HP Late charge Log
                    vpMod05129 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 129, 1) = "Y")  'Process HP SOA By Period
                    vpMod05130 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 130, 1) = "Y")  'Z-LU Letter Of Under Taking Master Accrual
                    vpMod05131 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 131, 1) = "Y")  'HP Application Reports
                    vpMod05132 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 132, 1) = "Y")  'E-Document - ZHP Agency 
                    vpMod05133 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 133, 1) = "Y")  'HP Appl Terms And Condition
                    vpMod05134 = (Mid(GetDrValue(pDrZSoft, "ZNApp05"), 134, 1) = "Y")  'Z-VT SA One Reverse
                End If
                vpApp05Rep = cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "App05Rep"))
                vpApp05RepVTOp = cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "App05RepVTOp"))
                vpApp02RepACOp = cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "App02AccRpt"))
                vppApp24Rep = cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "App24Rep"))
                ' 06 Z-PROSPECT
                ' ==============
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp06")) <> "" Then
                    vpMod0601 = (Mid(GetDrValue(pDrZSoft, "ZNApp06"), 1, 1) = "Y")
                    vpMod0602 = (Mid(GetDrValue(pDrZSoft, "ZNApp06"), 2, 1) = "Y")     ' Prospect
                    vpMod0603 = (Mid(GetDrValue(pDrZSoft, "ZNApp06"), 3, 1) = "Y")     ' Event / Action Enquiry
                    vpMod0604 = (Mid(GetDrValue(pDrZSoft, "ZNApp06"), 4, 1) = "Y")     ' Operation Report
                    vpMod0605 = (Mid(GetDrValue(pDrZSoft, "ZNApp06"), 5, 1) = "Y")     ' Product Setup
                    vpMod0606 = (Mid(GetDrValue(pDrZSoft, "ZNApp06"), 6, 1) = "Y")     ' Prospect Sourcing
                    vpMod0607 = (Mid(GetDrValue(pDrZSoft, "ZNApp06"), 7, 1) = "Y")     ' Activity Setup
                    vpMod0608 = (Mid(GetDrValue(pDrZSoft, "ZNApp06"), 8, 1) = "Y")     ' Prospect Grouping
                    vpMod0609 = (Mid(GetDrValue(pDrZSoft, "ZNApp06"), 9, 1) = "Y")     ' E-Document - Prospect
                    vpMod0610 = (Mid(GetDrValue(pDrZSoft, "ZNApp06"), 10, 1) = "Y")     ' E-Document - Activity
                    vpMod0611 = (Mid(GetDrValue(pDrZSoft, "ZNApp06"), 11, 1) = "Y")     ' E-Document - Prospect Source
                    vpMod0612 = (Mid(GetDrValue(pDrZSoft, "ZNApp06"), 12, 1) = "Y")     ' Business Activity
                    vpMod0613 = (Mid(GetDrValue(pDrZSoft, "ZNApp06"), 13, 1) = "Y")     ' Competitor 
                    vpMod0614 = (Mid(GetDrValue(pDrZSoft, "ZNApp06"), 14, 1) = "Y")     ' Project Milestones 
                End If

                ' 07 Z-SYSTEM
                ' ============
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp07")) <> "" Then
                    vpMod0701 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 1, 1) = "Y")
                    vpMod0702 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 2, 1) = "Y")     ' Parameter
                    vpMod0703 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 3, 1) = "Y")     ' Maintainence
                    vpMod0704 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 4, 1) = "Y")     ' Group Authority
                    vpMod0706 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 6, 1) = "Y")     ' Registry
                    vpMod0708 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 8, 1) = "Y")     ' Change Key
                    vpMod0709 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 9, 1) = "Y")     ' Event Log
                    vpMod0710 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 10, 1) = "Y")    ' SMS Server
                    vpMod0711 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 11, 1) = "Y")    ' Change Password
                    vpMod0712 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 12, 1) = "Y")    ' Import Data
                    vpMod0713 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 13, 1) = "Y")    ' Export Data
                    vpMod0714 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 14, 1) = "Y")    ' Doc Control
                    vpMod0715 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 15, 1) = "Y")    ' Hot Links
                    vpMod0716 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 16, 1) = "Y")     'Email Server
                    vpMod0717 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 17, 1) = "Y")     'Data Grid View Setup
                    vpMod0718 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 18, 1) = "Y")     'Hot Links - Button Picture Format
                    vpMod0719 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 19, 1) = "Y")     'E-Approval Function
                    vpMod0720 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 20, 1) = "Y")     'E-Approval Activate SMS Staff OTP Verify
                    vpMod0721 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 21, 1) = "Y")     'Web Solution Setup

                    vpMod0722 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 22, 1) = "Y")     'E-Approval Notification Setup
                    vpMod0723 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 23, 1) = "Y")     'E-Approval Notification Send
                    vpMod0724 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 24, 1) = "Y")     'Kiosk
                    vpMod0725 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 25, 1) = "Y")     'Email Account Setup
                    vpMod0726 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 26, 1) = "Y")     'Module Mapping
                    vpMod0727 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 27, 1) = "Y")     'Communication
                    vpMod0728 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 28, 1) = "Y")     'ZSOFT Colors Setup
                    vpMod0729 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 29, 1) = "Y")     'Screen Setup
                    vpMod0730 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 30, 1) = "Y")     'Consolidate Setup
                    vpMod0731 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 31, 1) = "Y")     'Tablet Group Authority
                    vpMod0732 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 32, 1) = "Y")     'Document Rev Log
                    vpMod0733 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 33, 1) = "Y")     'ZOOMM Group Authority
                    vpMod0734 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 34, 1) = "Y")     'Tablet
                    vpMod0735 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 35, 1) = "Y")     'Import PDF
                    vpMod0736 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 36, 1) = "Y")     'Mobile App Setup
                    vpMod0737 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 37, 1) = "Y")     'API Authorise
                    vpMod0738 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 38, 1) = "Y")     'Gallop AutoParts PL Data
                    vpMod0739 = (Mid(GetDrValue(pDrZSoft, "ZNApp07"), 39, 1) = "Y")     'Import From Nayax System
                End If

                ' 08 Z-LAW
                ' =========
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp08")) <> "" Then
                    vpMod0801 = (Mid(GetDrValue(pDrZSoft, "ZNApp08"), 1, 1) = "Y")
                    vpMod0802 = (Mid(GetDrValue(pDrZSoft, "ZNApp08"), 2, 1) = "Y")  ' Case
                    vpMod0803 = (Mid(GetDrValue(pDrZSoft, "ZNApp08"), 3, 1) = "Y")  ' Disbursement Master
                    vpMod0804 = (Mid(GetDrValue(pDrZSoft, "ZNApp08"), 4, 1) = "Y")  ' Event / Action Enquiry
                    vpMod0805 = (Mid(GetDrValue(pDrZSoft, "ZNApp08"), 5, 1) = "Y")  ' Legal Class / Roles / Events
                    vpMod0806 = (Mid(GetDrValue(pDrZSoft, "ZNApp08"), 6, 1) = "Y")  ' Role Enquiry
                    vpMod0807 = (Mid(GetDrValue(pDrZSoft, "ZNApp08"), 7, 1) = "Y")  ' Property Enquiry
                    vpMod0808 = (Mid(GetDrValue(pDrZSoft, "ZNApp08"), 8, 1) = "Y")  ' Management Report
                    vpMod0809 = (Mid(GetDrValue(pDrZSoft, "ZNApp08"), 9, 1) = "Y")  ' Client Account Process (LAW)
                End If

                ' 09 Z-ASSET
                ' ===========
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp09")) <> "" Then
                    vpMod0901 = (Mid(GetDrValue(pDrZSoft, "ZNApp09"), 1, 1) = "Y")
                    vpMod0902 = (Mid(GetDrValue(pDrZSoft, "ZNApp09"), 2, 1) = "Y")      ' Asset
                    vpMod0903 = (Mid(GetDrValue(pDrZSoft, "ZNApp09"), 3, 1) = "Y")      ' Asset Group
                    vpMod0904 = (Mid(GetDrValue(pDrZSoft, "ZNApp09"), 4, 1) = "Y")      ' Asset Class
                    vpMod0905 = (Mid(GetDrValue(pDrZSoft, "ZNApp09"), 5, 1) = "Y")      ' Asset Reports
                    vpMod0906 = (Mid(GetDrValue(pDrZSoft, "ZNApp09"), 6, 1) = "Y")      ' Asset Enquiry
                    vpMod0907 = (Mid(GetDrValue(pDrZSoft, "ZNApp09"), 7, 1) = "Y")      ' Asset Job Sheet
                    vpMod0908 = (Mid(GetDrValue(pDrZSoft, "ZNApp09"), 8, 1) = "Y")      ' GPS Label Setup
                    vpMod0909 = (Mid(GetDrValue(pDrZSoft, "ZNApp09"), 9, 1) = "Y")      '  E-Document - Asset File Master
                    vpMod0910 = (Mid(GetDrValue(pDrZSoft, "ZNApp09"), 10, 1) = "Y")      '  Job Sheet Multi Assets
                    vpMod0911 = (Mid(GetDrValue(pDrZSoft, "ZNApp09"), 11, 1) = "Y")      '  Asset Category
                    vpMod0912 = (Mid(GetDrValue(pDrZSoft, "ZNApp09"), 12, 1) = "Y")      '  Post To Rental
                    vpMod0913 = (Mid(GetDrValue(pDrZSoft, "ZNApp09"), 13, 1) = "Y")      '  Asset Module Setup
                End If

                ' 10 Z-FILETRACK
                ' ===============
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp10")) <> "" Then
                    vpMod1001 = (Mid(GetDrValue(pDrZSoft, "ZNApp10"), 1, 1) = "Y")
                    vpMod1002 = (Mid(GetDrValue(pDrZSoft, "ZNApp10"), 2, 1) = "Y")      ' File Group
                    vpMod1003 = (Mid(GetDrValue(pDrZSoft, "ZNApp10"), 3, 1) = "Y")      ' Document Registry
                    vpMod1004 = (Mid(GetDrValue(pDrZSoft, "ZNApp10"), 4, 1) = "Y")      ' Key Reference
                    vpMod1005 = (Mid(GetDrValue(pDrZSoft, "ZNApp10"), 5, 1) = "Y")      ' Event Action / Enquiry
                    vpMod1006 = (Mid(GetDrValue(pDrZSoft, "ZNApp10"), 6, 1) = "Y")      ' Operation Report
                    vpMod1007 = (Mid(GetDrValue(pDrZSoft, "ZNApp10"), 7, 1) = "Y")      ' Task Management
                    vpMod1008 = (Mid(GetDrValue(pDrZSoft, "ZNApp10"), 8, 1) = "Y")      ' Software Task
                End If

                ' 11 Z-ADMIN
                ' ===========
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp11")) <> "" Then
                    vpMod1101 = (Mid(GetDrValue(pDrZSoft, "ZNApp11"), 1, 1) = "Y")
                    vpMod1102 = (Mid(GetDrValue(pDrZSoft, "ZNApp11"), 2, 1) = "Y")      ' Incoming Mail
                    vpMod1103 = (Mid(GetDrValue(pDrZSoft, "ZNApp11"), 3, 1) = "Y")      ' Outgoing Mail
                    vpMod1104 = (Mid(GetDrValue(pDrZSoft, "ZNApp11"), 4, 1) = "Y")      ' General Disbursement
                    vpMod1105 = (Mid(GetDrValue(pDrZSoft, "ZNApp11"), 5, 1) = "Y")      ' E-Filing
                End If

                ' 12 Z-PROJECT
                ' =============
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp12")) <> "" Then
                    vpMod1201 = (Mid(GetDrValue(pDrZSoft, "ZNApp12"), 1, 1) = "Y")      ' ZProject Main
                    vpMod1202 = (Mid(GetDrValue(pDrZSoft, "ZNApp12"), 2, 1) = "Y")      ' Material Catalog
                    vpMod1203 = (Mid(GetDrValue(pDrZSoft, "ZNApp12"), 3, 1) = "Y")      ' Direct Cost
                    vpMod1204 = (Mid(GetDrValue(pDrZSoft, "ZNApp12"), 4, 1) = "Y")      ' Material Group
                    vpMod1205 = (Mid(GetDrValue(pDrZSoft, "ZNApp12"), 5, 1) = "Y")      ' Material Transfer
                    vpMod1206 = (Mid(GetDrValue(pDrZSoft, "ZNApp12"), 6, 1) = "Y")      ' Report
                    vpMod1207 = (Mid(GetDrValue(pDrZSoft, "ZNApp12"), 7, 1) = "Y")      ' Project
                    vpMod1208 = (Mid(GetDrValue(pDrZSoft, "ZNApp12"), 8, 1) = "Y")      ' Roles
                    vpMod1209 = (Mid(GetDrValue(pDrZSoft, "ZNApp12"), 9, 1) = "Y")      ' Sub Contract
                    vpMod1210 = (Mid(GetDrValue(pDrZSoft, "ZNApp12"), 10, 1) = "Y")     ' Direct Bill
                    vpMod1211 = (Mid(GetDrValue(pDrZSoft, "ZNApp12"), 11, 1) = "Y")     ' Direct Recv
                    vpMod1212 = (Mid(GetDrValue(pDrZSoft, "ZNApp12"), 12, 1) = "Y")     ' Variation Order Request
                    vpMod1213 = (Mid(GetDrValue(pDrZSoft, "ZNApp12"), 13, 1) = "Y")     ' Sub-Con Certification
                    vpMod1214 = (Mid(GetDrValue(pDrZSoft, "ZNApp12"), 14, 1) = "Y")     ' PR Items
                    vpMod1215 = (Mid(GetDrValue(pDrZSoft, "ZNApp12"), 15, 1) = "Y")     ' Mass Recalculate
                    vpMod1216 = (Mid(GetDrValue(pDrZSoft, "ZNApp12"), 16, 1) = "Y")     ' E-Document - ZPROJECT VO
                    vpMod1217 = (Mid(GetDrValue(pDrZSoft, "ZNApp12"), 17, 1) = "Y")     ' E-Document - ZPROJECT SUBCON
                    vpMod1218 = (Mid(GetDrValue(pDrZSoft, "ZNApp12"), 18, 1) = "Y")     ' E-Document - ZPROJECT SUBCONVO
                    vpMod1219 = (Mid(GetDrValue(pDrZSoft, "ZNApp12"), 19, 1) = "Y")     ' E-Document - ZPROJECT SUBCON CLAIM
                    vpMod1220 = (Mid(GetDrValue(pDrZSoft, "ZNApp12"), 20, 1) = "Y")     ' PROJECT CLAIM
                    vpMod1221 = (Mid(GetDrValue(pDrZSoft, "ZNApp12"), 21, 1) = "Y")     ' E-Document - ZPROJECT CLAIM
                    vpMod1222 = (Mid(GetDrValue(pDrZSoft, "ZNApp12"), 22, 1) = "Y")     ' Project Module Setup
                End If

                ' 13 Z-ENQUIRY
                ' =============
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp13")) <> "" Then
                    vpMod1301 = (Mid(GetDrValue(pDrZSoft, "ZNApp13"), 1, 1) = "Y")          'ENQUIRY
                    vpMod1302 = (Mid(GetDrValue(pDrZSoft, "ZNApp13"), 2, 1) = "Y")          'Reserved
                    vpMod1303 = (Mid(GetDrValue(pDrZSoft, "ZNApp13"), 3, 1) = "Y")          'WebEnquiry
                    vpMod1304 = (Mid(GetDrValue(pDrZSoft, "ZNApp13"), 4, 1) = "Y")          'FTPServer
                    vpMod1305 = (Mid(GetDrValue(pDrZSoft, "ZNApp13"), 5, 1) = "Y")          'Enquiry Module Setup
                    vpMod1306 = (Mid(GetDrValue(pDrZSoft, "ZNApp13"), 6, 1) = "Y")          'Monitoring Software Task
                    vpMod1307 = (Mid(GetDrValue(pDrZSoft, "ZNApp13"), 7, 1) = "Y")          'Monitoring Support
                    vpMod1308 = (Mid(GetDrValue(pDrZSoft, "ZNApp13"), 8, 1) = "Y")          'Sales Dashboard
                    vpMod1309 = (Mid(GetDrValue(pDrZSoft, "ZNApp13"), 9, 1) = "Y")          'KPI Evaluation Setup
                    vpMod1310 = (Mid(GetDrValue(pDrZSoft, "ZNApp13"), 10, 1) = "Y")         'Due Monitoring
                    vpMod1311 = (Mid(GetDrValue(pDrZSoft, "ZNApp13"), 11, 1) = "Y")         'Monitoring Design
                    vpMod1312 = (Mid(GetDrValue(pDrZSoft, "ZNApp13"), 12, 1) = "Y")         'Vehicle Sales by Salesman
                    vpMod1313 = (Mid(GetDrValue(pDrZSoft, "ZNApp13"), 13, 1) = "Y")         'Vehicle Listing - Format 1
                    vpMod1314 = (Mid(GetDrValue(pDrZSoft, "ZNApp13"), 14, 1) = "Y")         'Ops Enquiry
                    vpMod1315 = (Mid(GetDrValue(pDrZSoft, "ZNApp13"), 15, 1) = "Y")         'General Enquiry
                    vpMod1316 = (Mid(GetDrValue(pDrZSoft, "ZNApp13"), 16, 1) = "Y")         'Sales / Billing Enquiry
                    vpMod1317 = (Mid(GetDrValue(pDrZSoft, "ZNApp13"), 17, 1) = "Y")         'Payable Inv Enquiry
                    vpMod1318 = (Mid(GetDrValue(pDrZSoft, "ZNApp13"), 18, 1) = "Y")         'Sales / Part Enquiry
                    vpMod1319 = (Mid(GetDrValue(pDrZSoft, "ZNApp13"), 19, 1) = "Y")         'Sales & Purchase Enquiry
                    vpMod1320 = (Mid(GetDrValue(pDrZSoft, "ZNApp13"), 20, 1) = "Y")         'Performance Monitoring
                    vpMod1321 = (Mid(GetDrValue(pDrZSoft, "ZNApp13"), 21, 1) = "Y")         'Vehicle Monitoring
                    vpMod1322 = (Mid(GetDrValue(pDrZSoft, "ZNApp13"), 22, 1) = "Y")         'Vehicle Sales Board
                    vpMod1323 = (Mid(GetDrValue(pDrZSoft, "ZNApp13"), 23, 1) = "Y")         'Vehicle Year To Date Sales
                    vpMod1324 = (Mid(GetDrValue(pDrZSoft, "ZNApp13"), 24, 1) = "Y")         'Vehicle Sales Ranking
                    vpMod1325 = (Mid(GetDrValue(pDrZSoft, "ZNApp13"), 25, 1) = "Y")         'Monitoring Job Schedule
                    vpMod1326 = (Mid(GetDrValue(pDrZSoft, "ZNApp13"), 26, 1) = "Y")         'Management Dashboard
                End If

                ' 14 Z-STOCK
                ' ===========
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp14")) <> "" Then
                    vpMod1401 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 1, 1) = "Y")      ' STOCK
                    vpMod1402 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 2, 1) = "Y")      ' Goods Receive Note
                    vpMod1403 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 3, 1) = "Y")      ' Brand
                    vpMod1404 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 4, 1) = "Y")      ' Group
                    vpMod1405 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 5, 1) = "Y")      ' Location
                    vpMod1406 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 6, 1) = "Y")      ' Stock / Goods / Material File
                    vpMod1407 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 7, 1) = "Y")      ' Material Issue
                    vpMod1408 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 8, 1) = "Y")      ' Material Return
                    vpMod1409 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 9, 1) = "Y")      ' Material Transfer
                    vpMod1410 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 10, 1) = "Y")     ' Material Scrap
                    vpMod1411 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 11, 1) = "Y")     ' Material Conversion
                    vpMod1412 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 12, 1) = "Y")     ' Category
                    vpMod1413 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 13, 1) = "Y")     ' Synchronized Stock Master
                    vpMod1414 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 14, 1) = "Y")     ' Reports
                    vpMod1415 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 15, 1) = "Y")     ' Goods Transfer Note
                    vpMod1416 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 16, 1) = "Y")     ' Auto Generate PO
                    vpMod1417 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 17, 1) = "Y")     ' Stock Adjustment
                    vpMod1418 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 18, 1) = "Y")     ' Goods Return Note
                    vpMod1419 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 19, 1) = "Y")     ' Matrix Option
                    vpMod1420 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 20, 1) = "Y")     ' Recalculate balance
                    vpMod1421 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 21, 1) = "Y")     ' Packing / Export List
                    vpMod1422 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 22, 1) = "Y")     ' BOM / Assembly / Job
                    vpMod1423 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 23, 1) = "Y")     ' MES Main Table
                    vpMod1424 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 24, 1) = "Y")     ' Purchase Planner
                    vpMod1425 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 25, 1) = "Y")     ' Stock Out In-Holding
                    vpMod1426 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 26, 1) = "Y")     ' Stock Out Check-Out Counter
                    vpMod1427 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 27, 1) = "Y")     ' Delivery Summary
                    vpMod1428 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 28, 1) = "Y")     ' Delivery Success Notification
                    vpMod1429 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 29, 1) = "Y")     ' Delivery Failure Notification
                    vpMod1430 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 30, 1) = "Y")     ' StockID / Barcode Matching Input
                    vpMod1431 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 31, 1) = "Y")     ' Warehouse Activity Summary
                    vpMod1432 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 32, 1) = "Y")     ' Stock Inventory
                    vpMod1433 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 33, 1) = "Y")     ' Medication Expiry Date
                    vpMod1434 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 34, 1) = "Y")     ' Adjust Price
                    vpMod1435 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 35, 1) = "Y")     ' Product Catalog Replacement
                    vpMod1436 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 36, 1) = "Y")     ' Sales Enquiry
                    vpMod1437 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 37, 1) = "Y")     ' Min/Max Selling Price Adjustment
                    vpMod1438 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 38, 1) = "Y")      'No Decimal on Qty
                    vpMod1439 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 39, 1) = "Y")      'Encode Stock Qty 
                    vpMod1440 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 40, 1) = "Y")      'Stock Indent Planning
                    vpMod1441 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 41, 1) = "Y")      'Stock Module Setup
                    vpMod1442 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 42, 1) = "Y")      'Product / Item Unique ID Master
                    vpMod1443 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 43, 1) = "Y")      'Temporary Invoice
                    vpMod1444 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 44, 1) = "Y")      'Incoming Stock
                    vpMod1445 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 45, 1) = "Y")      'Price List
                    vpMod1446 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 46, 1) = "Y")      'CHH STOCK
                    vpMod1447 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 47, 1) = "Y")      'CHH PRODUCT CATALOG
                    vpMod1448 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 48, 1) = "Y")      'CHH TEMPORARY INVOICE
                    vpMod1449 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 49, 1) = "Y")     ' Product Catalog CatGrpMat
                    vpMod1450 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 50, 1) = "Y")     ' Class
                    vpMod1451 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 51, 1) = "Y")      'E-Document - Stock Category
                    vpMod1452 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 52, 1) = "Y")     ' E-Document - Stock Class
                    vpMod1453 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 53, 1) = "Y")     ' E-Document - Stock Group
                    vpMod1454 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 54, 1) = "Y")     ' GRN Import Terminal File
                    vpMod1455 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 55, 1) = "Y")     ' Stock Enquiry
                    vpMod1456 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 56, 1) = "Y")     ' Auto Encrypt
                    vpMod1457 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 57, 1) = "Y")     ' Sales Invoice
                    vpMod1458 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 58, 1) = "Y")     ' Package Item Setup
                    vpMod1459 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 59, 1) = "Y")     ' Stock Packing List
                    vpMod1460 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 60, 1) = "Y")     ' View Vendor Part No Event Log
                    vpMod1461 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 61, 1) = "Y")     ' Indent Customer Packing List
                    vpMod1462 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 62, 1) = "Y")     ' Indent Supplier Packing List
                    vpMod1463 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 63, 1) = "Y")     ' UnDelivered Indent Stock - Customer
                    vpMod1464 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 64, 1) = "Y")     ' Supplier Confirmation(PI)
                    vpMod1465 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 65, 1) = "Y")     ' Batch Stock Price Adjustment (By Value)
                    vpMod1466 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 66, 1) = "Y")     ' Customer Packing List
                    vpMod1467 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 67, 1) = "Y")     ' Supplier Packing List
                    vpMod1468 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 68, 1) = "Y")     ' Delivery Schedule
                    vpMod1469 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 69, 1) = "Y")     ' Stock Pick List
                    vpMod1470 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 70, 1) = "Y")     ' Stock Relabeling
                    vpMod1471 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 71, 1) = "Y")     ' Warehouse Activity Summary2
                    vpMod1472 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 72, 1) = "Y")     ' Merchandizer Master
                    vpMod1473 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 73, 1) = "Y")     ' Stock Pick List(Carton)
                    vpMod1474 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 74, 1) = "Y")     ' Arrange Delivery
                    vpMod1475 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 75, 1) = "Y")     ' Purchase Enquiry
                    vpMod1476 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 76, 1) = "Y")     ' E-Document - Stock Supplier Confirmation
                    vpMod1477 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 77, 1) = "Y")     ' E-Document - Goods Receive Note
                    vpMod1478 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 78, 1) = "Y")     ' E-Document - Customer Packing List
                    vpMod1479 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 79, 1) = "Y")     ' E-Document - Supplier Packing List
                    vpMod1480 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 80, 1) = "Y")     ' Stock Out Holding Area 
                    vpMod1481 = (Mid(GetDrValue(pDrZSoft, "ZNApp14"), 81, 1) = "Y")     ' Check Out Carton
                End If

                ' 15 Z-FILE
                ' ==========
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp15")) <> "" Then
                    vpMod1501 = (Mid(GetDrValue(pDrZSoft, "ZNApp15"), 1, 1) = "Y")      ' ZFile Main
                    vpMod1502 = (Mid(GetDrValue(pDrZSoft, "ZNApp15"), 2, 1) = "Y")      ' File Registry
                    vpMod1503 = (Mid(GetDrValue(pDrZSoft, "ZNApp15"), 3, 1) = "Y")      ' File Movement
                    vpMod1504 = (Mid(GetDrValue(pDrZSoft, "ZNApp15"), 4, 1) = "Y")      ' Staff
                    vpMod1505 = (Mid(GetDrValue(pDrZSoft, "ZNApp15"), 5, 1) = "Y")      ' Outstanding Task
                End If

                ' 16 Z-JOB
                ' =========
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp16")) <> "" Then
                    vpMod1601 = (Mid(GetDrValue(pDrZSoft, "ZNApp16"), 1, 1) = "Y")      ' ZJob Main
                    vpMod1602 = (Mid(GetDrValue(pDrZSoft, "ZNApp16"), 2, 1) = "Y")      ' Job File
                    vpMod1603 = (Mid(GetDrValue(pDrZSoft, "ZNApp16"), 3, 1) = "Y")      ' Job Scope File
                    vpMod1604 = (Mid(GetDrValue(pDrZSoft, "ZNApp16"), 4, 1) = "Y")      ' Vessle File
                    vpMod1605 = (Mid(GetDrValue(pDrZSoft, "ZNApp16"), 5, 1) = "Y")      ' Job Reports
                End If

                ' 17 Z-HR
                ' ========
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp17")) <> "" Then
                    vpMod1701 = (Mid(GetDrValue(pDrZSoft, "ZNApp17"), 1, 1) = "Y")      ' ZHR Main
                    vpMod1702 = (Mid(GetDrValue(pDrZSoft, "ZNApp17"), 2, 1) = "Y")      ' Leave Application
                    vpMod1703 = (Mid(GetDrValue(pDrZSoft, "ZNApp17"), 3, 1) = "Y")      ' Employee Timesheet
                    vpMod1704 = (Mid(GetDrValue(pDrZSoft, "ZNApp17"), 4, 1) = "Y")      ' Employee File
                    vpMod1705 = (Mid(GetDrValue(pDrZSoft, "ZNApp17"), 5, 1) = "Y")      ' Employee Skill File
                    vpMod1706 = (Mid(GetDrValue(pDrZSoft, "ZNApp17"), 6, 1) = "Y")      ' Profession File
                    vpMod1707 = (Mid(GetDrValue(pDrZSoft, "ZNApp17"), 7, 1) = "Y")      ' Nationality File
                    vpMod1708 = (Mid(GetDrValue(pDrZSoft, "ZNApp17"), 8, 1) = "Y")      ' Country File
                    vpMod1709 = (Mid(GetDrValue(pDrZSoft, "ZNApp17"), 9, 1) = "Y")      ' HR Reports
                    vpMod1710 = (Mid(GetDrValue(pDrZSoft, "ZNApp17"), 10, 1) = "Y")     ' Department File
                    vpMod1711 = (Mid(GetDrValue(pDrZSoft, "ZNApp17"), 11, 1) = "Y")     ' Leave Analysis
                    vpMod1712 = (Mid(GetDrValue(pDrZSoft, "ZNApp17"), 12, 1) = "Y")     ' Attendance Analysis
                    vpMod1713 = (Mid(GetDrValue(pDrZSoft, "ZNApp17"), 13, 1) = "Y")     ' Daily Attendance Record
                    vpMod1714 = (Mid(GetDrValue(pDrZSoft, "ZNApp17"), 14, 1) = "Y")     ' Leave Entitlement Group

                    vpMod1715 = (Mid(GetDrValue(pDrZSoft, "ZNApp17"), 15, 1) = "Y")     'E-Document Employee Skill/Certification
                    vpMod1716 = (Mid(GetDrValue(pDrZSoft, "ZNApp17"), 16, 1) = "Y")    'E-Document Leave Application
                    vpMod1717 = (Mid(GetDrValue(pDrZSoft, "ZNApp17"), 17, 1) = "Y")     'E-Approval Leave Application
                    vpMod1718 = (Mid(GetDrValue(pDrZSoft, "ZNApp17"), 18, 1) = "Y")     'HR Claim
                    vpMod1719 = (Mid(GetDrValue(pDrZSoft, "ZNApp17"), 19, 1) = "Y")     'E-Approval HR Claim
                    vpMod1720 = (Mid(GetDrValue(pDrZSoft, "ZNApp17"), 20, 1) = "Y")     'E-Document HR Claim
                    vpMod1721 = (Mid(GetDrValue(pDrZSoft, "ZNApp17"), 21, 1) = "Y")     'E-Document HR Claim Detail
                End If

                ' 18 Z-POS
                ' =========
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp18")) <> "" Then
                    vpMod1801 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 1, 1) = "Y")     ' ZPOS Main
                    vpMod1802 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 2, 1) = "Y")     ' POS Screen
                    vpMod1803 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 3, 1) = "Y")     ' Branch / Warehouse
                    vpMod1804 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 4, 1) = "Y")     ' POS Terminal
                    vpMod1805 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 5, 1) = "Y")     ' POS Sales Monioring
                    vpMod1806 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 6, 1) = "Y")     ' POS Settlement Type
                    vpMod1807 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 7, 1) = "Y")     ' POS Reports
                    vpMod1808 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 8, 1) = "Y")     ' POS Promotion
                    vpMod1809 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 9, 1) = "Y")     ' POS Credit
                    vpMod1810 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 10, 1) = "Y")    ' POS Stock Item
                    vpMod1811 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 11, 1) = "Y")    ' POS Stock Enquiry
                    vpMod1812 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 12, 1) = "Y")    ' POS Panel
                    vpMod1813 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 13, 1) = "Y")    ' Branch - Panel
                    vpMod1814 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 14, 1) = "Y")    ' POS Room/Loca
                    vpMod1815 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 15, 1) = "Y")    ' Member
                    vpMod1816 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 16, 1) = "Y")    ' Member Type
                    vpMod1817 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 17, 1) = "Y")    ' Sales Staff
                    vpMod1818 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 18, 1) = "Y")    ' Price Adjustment
                    vpMod1819 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 19, 1) = "Y")    ' ZPOS UTEL
                    vpMod1820 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 20, 1) = "Y")    ' Branch Performance Template
                    vpMod1821 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 21, 1) = "Y")    ' Cash Declaration History
                    vpMod1822 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 22, 1) = "Y")    ' POS Redemption
                    vpMod1823 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 23, 1) = "Y")    ' POS Redemption Screen
                    vpMod1824 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 24, 1) = "Y")    ' Connection Setup
                    vpMod1825 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 25, 1) = "Y")    ' Download & Upload Orders
                    vpMod1826 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 26, 1) = "Y")    ' Voucher
                    vpMod1827 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 27, 1) = "Y")    ' Sales Invoice
                    vpMod1828 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 28, 1) = "Y")    ' Order Screen
                    vpMod1829 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 29, 1) = "Y")    ' Kitchen Monitor
                    vpMod1830 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 30, 1) = "Y")    ' Kiosk Screen
                    vpMod1831 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 31, 1) = "Y")    ' Queue Display
                    vpMod1832 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 32, 1) = "Y")    ' Connection Setup
                    vpMod1833 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 33, 1) = "Y")    ' Download & Upload Orders
                    vpMod1834 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 34, 1) = "Y")    ' Item Price Adjustment
                    vpMod1835 = (Mid(GetDrValue(pDrZSoft, "ZNApp18"), 35, 1) = "Y")    ' Tables
                End If

                ' 19 Z-WORKSHOP
                ' ==============
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp19")) <> "" Then
                    vpMod1901 = (Mid(GetDrValue(pDrZSoft, "ZNApp19"), 1, 1) = "Y")      ' ZWorkshop Main
                    vpMod1902 = (Mid(GetDrValue(pDrZSoft, "ZNApp19"), 2, 1) = "Y")      ' Workshop Job/WorkOrder Order
                    vpMod1903 = (Mid(GetDrValue(pDrZSoft, "ZNApp19"), 3, 1) = "Y")      ' Company
                    vpMod1904 = (Mid(GetDrValue(pDrZSoft, "ZNApp19"), 4, 1) = "Y")      ' Person
                    vpMod1905 = (Mid(GetDrValue(pDrZSoft, "ZNApp19"), 5, 1) = "Y")      ' Vehicle Information
                    vpMod1906 = (Mid(GetDrValue(pDrZSoft, "ZNApp19"), 6, 1) = "Y")      ' Service/Complaint Master List
                    vpMod1907 = (Mid(GetDrValue(pDrZSoft, "ZNApp19"), 7, 1) = "Y")      ' Stock/Part Module
                    vpMod1908 = (Mid(GetDrValue(pDrZSoft, "ZNApp19"), 8, 1) = "Y")      ' Staff File
                    vpMod1909 = (Mid(GetDrValue(pDrZSoft, "ZNApp19"), 9, 1) = "Y")      ' Vehicle Type File
                    vpMod1910 = (Mid(GetDrValue(pDrZSoft, "ZNApp19"), 10, 1) = "Y")     ' Vehicle Make/Model Master List
                    vpMod1911 = (Mid(GetDrValue(pDrZSoft, "ZNApp19"), 11, 1) = "Y")     ' Operaion Enquiry Module
                    vpMod1912 = (Mid(GetDrValue(pDrZSoft, "ZNApp19"), 12, 1) = "Y")     ' Operation Reports
                    vpMod1913 = (Mid(GetDrValue(pDrZSoft, "ZNApp19"), 13, 1) = "Y")     ' Labour Master File
                    vpMod1914 = (Mid(GetDrValue(pDrZSoft, "ZNApp19"), 14, 1) = "Y")     ' Accident Detail
                    vpMod1915 = (Mid(GetDrValue(pDrZSoft, "ZNApp19"), 15, 1) = "Y")     ' Vehicle Make Master List
                    vpMod1916 = (Mid(GetDrValue(pDrZSoft, "ZNApp19"), 16, 1) = "Y")     ' Billing/Sales/Parts Enquiry
                    vpMod1917 = (Mid(GetDrValue(pDrZSoft, "ZNApp19"), 17, 1) = "Y")     ' Quotation Module
                    vpMod1918 = (Mid(GetDrValue(pDrZSoft, "ZNApp19"), 18, 1) = "Y")     ' Workshop Module Setup
                    vpMod1919 = (Mid(GetDrValue(pDrZSoft, "ZNApp19"), 19, 1) = "Y")     ' Export CSV File
                    vpMod1920 = (Mid(GetDrValue(pDrZSoft, "ZNApp19"), 20, 1) = "Y")     ' Work Order Claim
                    vpMod1921 = (Mid(GetDrValue(pDrZSoft, "ZNApp19"), 21, 1) = "Y")     ' E-Document
                    vpMod1922 = (Mid(GetDrValue(pDrZSoft, "ZNApp19"), 22, 1) = "Y")     ' Generate DN/CN for work shop claim
                    vpMod1923 = (Mid(GetDrValue(pDrZSoft, "ZNApp19"), 23, 1) = "Y")     ' Import Excel
                    vpMod1924 = (Mid(GetDrValue(pDrZSoft, "ZNApp19"), 24, 1) = "Y")     ' Technician Clock In And Clock Out
                    vpMod1925 = (Mid(GetDrValue(pDrZSoft, "ZNApp19"), 25, 1) = "Y")     ' Incentive Setup
                    vpMod1926 = (Mid(GetDrValue(pDrZSoft, "ZNApp19"), 26, 1) = "Y")     ' Disincentive Setup
                    vpMod1927 = (Mid(GetDrValue(pDrZSoft, "ZNApp19"), 27, 1) = "Y")     ' Incentive Summary
                End If

                ' 21 Z-RENTAL / Z-HIRE
                ' =====================
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp21")) <> "" Then
                    vpMod2101 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 1, 1) = "Y")      ' ZHire Main
                    vpMod2102 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 2, 1) = "Y")      ' Hire/Leasing Agreement
                    vpMod2103 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 3, 1) = "Y")      ' Operation Documents
                    vpMod2104 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 4, 1) = "Y")      ' Operation Reports
                    vpMod2105 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 5, 1) = "Y")      ' Replacement Note
                    vpMod2106 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 6, 1) = "Y")      ' Movement Note
                    vpMod2107 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 7, 1) = "Y")      ' Return Note
                    vpMod2108 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 8, 1) = "Y")      ' Billing Schedule
                    vpMod2109 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 9, 1) = "Y")      ' Matters Module
                    vpMod2110 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 10, 1) = "Y")     ' Certification
                    vpMod2111 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 11, 1) = "Y")     ' Additional Cost Type
                    vpMod2112 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 12, 1) = "Y")     ' Rental Price List
                    vpMod2113 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 13, 1) = "Y")     ' Preferred Customer
                    vpMod2114 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 14, 1) = "Y")     ' Rental Items
                    vpMod2115 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 15, 1) = "Y")     ' Rental Item Status
                    vpMod2116 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 16, 1) = "Y")     ' Rental Item Availability
                    vpMod2117 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 17, 1) = "Y")     ' Rental Item Cost Add-Ons
                    vpMod2118 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 18, 1) = "Y")     ' Rental Item Class
                    vpMod2119 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 19, 1) = "Y")     ' Rental Item Group
                    vpMod2120 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 20, 1) = "Y")     ' Rental Item Brand
                    vpMod2121 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 21, 1) = "Y")     ' Rental Item Body Type
                    vpMod2122 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 22, 1) = "Y")     ' Rental Operation Enquiry
                    vpMod2123 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 23, 1) = "Y")     ' Rental Billing Group
                    vpMod2124 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 24, 1) = "Y")     ' Job Sheet / Service Sheet
                    vpMod2125 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 25, 1) = "Y")     ' GPS Tracking
                    vpMod2126 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 26, 1) = "Y")     ' Seasonal Period
                    vpMod2127 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 27, 1) = "Y")     ' Member
                    vpMod2128 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 28, 1) = "Y")     ' E-Document - Rental Contract
                    vpMod2129 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 29, 1) = "Y")     ' E-Document - Replacement Note
                    vpMod2130 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 30, 1) = "Y")     ' E-Document - Movement Note
                    vpMod2131 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 31, 1) = "Y")     ' E-Document - Return Note
                    vpMod2132 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 32, 1) = "Y")     ' E-Document - Rental Item
                    vpMod2133 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 33, 1) = "Y")     ' Rental Module Setup
                    vpMod2134 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 34, 1) = "Y")     ' Rental Module Setup
                    vpMod2135 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 35, 1) = "Y")     ' Prepayment
                    vpMod2136 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 36, 1) = "Y")     ' Rental Contract Link Deposit Module
                    vpMod2137 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 37, 1) = "Y")     '  Rental Item Depreciation
                    vpMod2138 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 38, 1) = "Y")     ' Check List Master
                    vpMod2139 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 39, 1) = "Y")     ' E-Approval - Rental Contract
                    vpMod2140 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 40, 1) = "Y")     ' E-Approval - Replacement Note
                    vpMod2141 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 41, 1) = "Y")     ' E-Approval - Return Note
                    vpMod2142 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 42, 1) = "Y")     ' Delivery Order
                    vpMod2143 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 43, 1) = "Y")     ' Return Order
                    vpMod2144 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 44, 1) = "Y")     ' Reservation
                    vpMod2145 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 45, 1) = "Y")     ' Billing Schedule - SMS Bills
                    vpMod2146 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 46, 1) = "Y")     ' Damage Assessment
                    vpMod2147 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 47, 1) = "Y")     ' Item Available Listing
                    vpMod2148 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 48, 1) = "Y")     ' Rental Quotation
                    vpMod2149 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 49, 1) = "Y")     ' Renewal Report
                    vpMod2150 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 50, 1) = "Y")     ' Billing Schedule Email
                    vpMod2151 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 51, 1) = "Y")     ' Machinery Report
                    vpMod2152 = (Mid(GetDrValue(pDrZSoft, "ZNApp21"), 52, 1) = "Y")     ' Rental Integrate Work Order from Link Company
                End If

                ' 22 Z-PAYROLL
                ' ==============
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp22")) <> "" Then
                    vpMod2201 = (Mid(GetDrValue(pDrZSoft, "ZNApp22"), 1, 1) = "Y")      ' ZPayroll Main
                    vpMod2202 = (Mid(GetDrValue(pDrZSoft, "ZNApp22"), 2, 1) = "Y")      ' Employee
                    vpMod2203 = (Mid(GetDrValue(pDrZSoft, "ZNApp22"), 3, 1) = "Y")      ' Fund
                    vpMod2204 = (Mid(GetDrValue(pDrZSoft, "ZNApp22"), 4, 1) = "Y")      ' FWL
                    vpMod2205 = (Mid(GetDrValue(pDrZSoft, "ZNApp22"), 5, 1) = "Y")      ' CPF
                    vpMod2206 = (Mid(GetDrValue(pDrZSoft, "ZNApp22"), 6, 1) = "Y")      ' Bank
                    vpMod2207 = (Mid(GetDrValue(pDrZSoft, "ZNApp22"), 7, 1) = "Y")      ' Allowance
                    vpMod2208 = (Mid(GetDrValue(pDrZSoft, "ZNApp22"), 8, 1) = "Y")      ' Deduction
                    vpMod2209 = (Mid(GetDrValue(pDrZSoft, "ZNApp22"), 9, 1) = "Y")      ' Shift
                    vpMod2210 = (Mid(GetDrValue(pDrZSoft, "ZNApp22"), 10, 1) = "Y")     ' Bonus
                    vpMod2211 = (Mid(GetDrValue(pDrZSoft, "ZNApp22"), 11, 1) = "Y")     ' OT
                    vpMod2212 = (Mid(GetDrValue(pDrZSoft, "ZNApp22"), 12, 1) = "Y")     ' Cost Center
                    vpMod2213 = (Mid(GetDrValue(pDrZSoft, "ZNApp22"), 13, 1) = "Y")     ' Computation
                    vpMod2214 = (Mid(GetDrValue(pDrZSoft, "ZNApp22"), 14, 1) = "Y")     ' SDL
                    vpMod2215 = (Mid(GetDrValue(pDrZSoft, "ZNApp22"), 15, 1) = "Y")     ' Time Clock
                    vpMod2216 = (Mid(GetDrValue(pDrZSoft, "ZNApp22"), 16, 1) = "Y")     ' Manual Hours
                    vpMod2217 = (Mid(GetDrValue(pDrZSoft, "ZNApp22"), 17, 1) = "Y")     ' Allowance / Deduction
                    vpMod2218 = (Mid(GetDrValue(pDrZSoft, "ZNApp22"), 18, 1) = "Y")     ' Mass Change Project Code
                    vpMod2219 = (Mid(GetDrValue(pDrZSoft, "ZNApp22"), 19, 1) = "Y")     ' Distribute Payroll to Project
                    vpMod2220 = (Mid(GetDrValue(pDrZSoft, "ZNApp22"), 20, 1) = "Y")     ' Payroll Reports
                    vpMod2221 = (Mid(GetDrValue(pDrZSoft, "ZNApp22"), 21, 1) = "Y")     ' Pay Revision
                    vpMod2222 = (Mid(GetDrValue(pDrZSoft, "ZNApp22"), 22, 1) = "Y")     ' Payroll Module Setup
                    vpMod2223 = (Mid(GetDrValue(pDrZSoft, "ZNApp22"), 23, 1) = "Y")     ' Benefit In Kind

                End If

                ' 23 Z-NATURE
                ' ============
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp23")) <> "" Then
                    vpMod2301 = (Mid(GetDrValue(pDrZSoft, "ZNApp23"), 1, 1) = "Y")      ' ZNature Main
                    vpMod2302 = (Mid(GetDrValue(pDrZSoft, "ZNApp23"), 2, 1) = "Y")      ' Package Master
                    vpMod2303 = (Mid(GetDrValue(pDrZSoft, "ZNApp23"), 3, 1) = "Y")      ' Product Master
                    vpMod2304 = (Mid(GetDrValue(pDrZSoft, "ZNApp23"), 4, 1) = "Y")      ' Service Master
                    vpMod2305 = (Mid(GetDrValue(pDrZSoft, "ZNApp23"), 5, 1) = "Y")      ' Member
                    vpMod2306 = (Mid(GetDrValue(pDrZSoft, "ZNApp23"), 6, 1) = "Y")      ' Client Package Master
                    vpMod2307 = (Mid(GetDrValue(pDrZSoft, "ZNApp23"), 7, 1) = "Y")      ' Employee File
                    vpMod2308 = (Mid(GetDrValue(pDrZSoft, "ZNApp23"), 8, 1) = "Y")      ' Brand File
                    vpMod2309 = (Mid(GetDrValue(pDrZSoft, "ZNApp23"), 9, 1) = "Y")      ' Group File
                    vpMod2310 = (Mid(GetDrValue(pDrZSoft, "ZNApp23"), 10, 1) = "Y")     ' Category File
                    vpMod2311 = (Mid(GetDrValue(pDrZSoft, "ZNApp23"), 11, 1) = "Y")     ' Treatment Records
                    vpMod2312 = (Mid(GetDrValue(pDrZSoft, "ZNApp23"), 12, 1) = "Y")     ' Operation Reports
                End If

                ' 24 Z-SERVICE
                ' =============
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp24")) <> "" Then
                    vpMod2401 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 1, 1) = "Y")      ' ZService Main
                    vpMod2402 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 2, 1) = "Y")      ' Receive Notes
                    vpMod2403 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 3, 1) = "Y")      ' Repair In Progress
                    vpMod2404 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 4, 1) = "Y")      ' Return Note
                    vpMod2405 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 5, 1) = "Y")      ' Fault/Rectification
                    vpMod2406 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 6, 1) = "Y")      ' Parts/Product List
                    vpMod2407 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 7, 1) = "Y")      ' Category
                    vpMod2408 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 8, 1) = "Y")      ' Group
                    vpMod2409 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 9, 1) = "Y")      ' Brand/Model
                    vpMod2410 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 10, 1) = "Y")     ' Employee/Staff File
                    vpMod2411 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 11, 1) = "Y")     ' Operation Reports
                    vpMod2412 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 12, 1) = "Y")     ' Service Contract
                    '[/jiancheng] 20130730 ST201307-190
                    vpMod2413 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 13, 1) <> "N")     ' Service Record
                    vpMod2414 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 14, 1) <> "N")     ' Job Order
                    '[jiancheng/] 20130730 ST201307-190
                    vpMod2415 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 15, 1) <> "N")   'Due Date Monitoring  '[jiancheng] 20131024 ST201310-105
                    vpMod2416 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 16, 1) <> "N")   'Down Load  '[jiancheng] 20131128 ST201311-148
                    vpMod2417 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 17, 1) <> "N")   'Event Monitoring  '[jiancheng] 20131224 ST201312-126
                    vpMod2418 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 18, 1) <> "N")   'Service Scheduling

                    '[Jackson] 20140411 ST201404-000101
                    vpMod2419 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 19, 1) <> "N")   'Incident Tracking
                    'vpMod2420 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 20, 1) <> "N")   'Software Task KILL
                    vpMod2420 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 20, 1) <> "N")   'Contact Group
                    vpMod2421 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 21, 1) <> "N")   'Billing Schedule
                    vpMod2422 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 22, 1) <> "N")   'Client Assets
                    vpMod2423 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 23, 1) <> "N")   'Job History Enquiry
                    vpMod2424 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 24, 1) <> "N")   'Service History Enquiry
                    'vpMod2426 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 26, 1) <> "N")   'Due Date Monitoring
                    'vpMod2427 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 27, 1) <> "N")   'Event Monitoring
                    '[Jackson] 20140411 ST201404-000101
                    vpMod2425 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 25, 1) <> "N")   'Software Task Enquiry
                    vpMod2426 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 26, 1) <> "N")   'Product / Item Unique ID Master
                    vpMod2427 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 27, 1) <> "N")   'Product / Item Unique ID Master
                    vpMod2428 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 28, 1) <> "N")   'Direct Cost Documents
                    vpMod2429 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 29, 1) = "Y")  'E-Document - Job Order
                    vpMod2430 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 30, 1) = "Y")  'E-Document - Service Contract
                    vpMod2431 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 31, 1) = "Y")   'E-Document - Service Record
                    vpMod2432 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 32, 1) = "Y")   'E-Document - Incident Module
                    vpMod2433 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 33, 1) = "Y")  'E-Document - Client Asset Module
                    vpMod2434 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 34, 1) = "Y")  'Main Job Order
                    vpMod2435 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 35, 1) = "Y")  ' E-Approval - Service Record
                    vpMod2436 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 36, 1) = "Y")  ' Service Record Assignment By Single Team
                    vpMod2437 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 37, 1) = "Y")  ' Material Group
                    vpMod2438 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 38, 1) = "Y")  ' Catalog / Material
                    vpMod2439 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 39, 1) = "Y")  'Mass Change Team ID
                    vpMod2440 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 40, 1) = "Y")  'E-Document - Software Task
                    vpMod2441 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 41, 1) = "Y")   'Clasfication Category
                    vpMod2442 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 42, 1) = "Y")   'Clasfication Group
                    vpMod2443 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 43, 1) = "Y")  'Clasfication Brand/Model
                    vpMod2444 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 44, 1) = "Y")  'Department
                    vpMod2445 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 45, 1) = "Y")  ' Holidays Master
                    vpMod2446 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 46, 1) = "Y")  ' Contract Group
                    vpMod2447 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 47, 1) = "Y")  ' Service Frequency
                    vpMod2448 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 48, 1) = "Y")  ' Services Master
                    vpMod2449 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 49, 1) = "Y")  'Schedule Type Master
                    vpMod2450 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 50, 1) = "Y")  'Ops Team Master
                    vpMod2451 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 51, 1) = "Y")   'Target Master
                    vpMod2452 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 52, 1) = "Y")   'Target Status Setup
                    vpMod2453 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 53, 1) = "Y")  'Vehicle
                    vpMod2454 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 54, 1) = "Y")  'Vehicle Allocation
                    vpMod2455 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 55, 1) = "Y")  'Z-Service Master Setup
                    vpMod2456 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 56, 1) = "Y")  'Schedule Interval Setup
                    vpMod2457 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 57, 1) = "Y")  'Contract Group Category
                    vpMod2458 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 58, 1) = "Y")  'Contract Group Value Enquiry
                    vpMod2459 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 59, 1) = "Y")  'Job Billing
                    vpMod2460 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 60, 1) = "Y")  'Auto Email - Service Record
                    vpMod2461 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 61, 1) = "Y")  'Software Department Monitoring
                    vpMod2462 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 62, 1) = "Y")  'Job Schedule Template
                    vpMod2463 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 63, 1) = "Y")  'Job Schedule
                    vpMod2464 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 64, 1) = "Y")  'E-Submit / UnSubmit
                    vpMod2465 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 65, 1) = "Y")  'Job Schedule Subject Master
                    vpMod2466 = (Mid(GetDrValue(pDrZSoft, "ZNApp24"), 66, 1) = "Y")  'Service Revenue Export Excel
                End If

                ' 25 Z-STATS
                ' ===========
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp25")) <> "" Then
                    vpMod2501 = (Mid(GetDrValue(pDrZSoft, "ZNApp25"), 1, 1) = "Y")      ' ZStats Main
                    vpMod2502 = (Mid(GetDrValue(pDrZSoft, "ZNApp25"), 2, 1) = "Y")      ' Client Case Master
                    vpMod2503 = (Mid(GetDrValue(pDrZSoft, "ZNApp25"), 3, 1) = "Y")      ' Billing
                    vpMod2504 = (Mid(GetDrValue(pDrZSoft, "ZNApp25"), 4, 1) = "Y")      ' Role Enquiry
                    vpMod2505 = (Mid(GetDrValue(pDrZSoft, "ZNApp25"), 5, 1) = "Y")      ' Task / Event Management
                    vpMod2506 = (Mid(GetDrValue(pDrZSoft, "ZNApp25"), 6, 1) = "Y")      ' Company File
                    vpMod2507 = (Mid(GetDrValue(pDrZSoft, "ZNApp25"), 7, 1) = "Y")      ' Person File
                    vpMod2508 = (Mid(GetDrValue(pDrZSoft, "ZNApp25"), 8, 1) = "Y")      ' Class / Sub Class
                    vpMod2509 = (Mid(GetDrValue(pDrZSoft, "ZNApp25"), 9, 1) = "Y")      ' Disbursement Master
                    vpMod2510 = (Mid(GetDrValue(pDrZSoft, "ZNApp25"), 10, 1) = "Y")     ' File Management Report
                    vpMod2511 = (Mid(GetDrValue(pDrZSoft, "ZNApp25"), 11, 1) = "Y")     ' Role Master
                End If

                ' 26 Z-CLINIC
                ' ============
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp26")) <> "" Then
                    vpMod2601 = (Mid(GetDrValue(pDrZSoft, "ZNApp26"), 1, 1) = "Y")      ' ZClinic Main
                    vpMod2602 = (Mid(GetDrValue(pDrZSoft, "ZNApp26"), 2, 1) = "Y")      ' Queue
                    vpMod2603 = (Mid(GetDrValue(pDrZSoft, "ZNApp26"), 3, 1) = "Y")      ' Consultations
                    vpMod2604 = (Mid(GetDrValue(pDrZSoft, "ZNApp26"), 4, 1) = "Y")      ' Patient Particulars
                    vpMod2605 = (Mid(GetDrValue(pDrZSoft, "ZNApp26"), 5, 1) = "Y")      ' Employee Particulars
                    vpMod2606 = (Mid(GetDrValue(pDrZSoft, "ZNApp26"), 6, 1) = "Y")      ' Room Occupation
                    vpMod2607 = (Mid(GetDrValue(pDrZSoft, "ZNApp26"), 7, 1) = "Y")      ' Inventory / Medication
                    vpMod2608 = (Mid(GetDrValue(pDrZSoft, "ZNApp26"), 8, 1) = "Y")      ' Operational Reports
                    vpMod2609 = (Mid(GetDrValue(pDrZSoft, "ZNApp26"), 9, 1) = "Y")      ' Allergy / Chronic Illness List
                    vpMod2610 = (Mid(GetDrValue(pDrZSoft, "ZNApp26"), 10, 1) = "Y")     ' Donor Particulars
                    vpMod2611 = (Mid(GetDrValue(pDrZSoft, "ZNApp26"), 11, 1) = "Y")     ' Member Particulars '--/
                    vpMod2612 = (Mid(GetDrValue(pDrZSoft, "ZNApp26"), 12, 1) = "Y")     ' Donation Receipt [ANDREW] 310108 1806 ST0801-27
                    vpMod2613 = (Mid(GetDrValue(pDrZSoft, "ZNApp26"), 13, 1) = "Y")     ' Membership Receipt [ANDREW] 240508 1045 ST0805-78
                    vpMod2614 = (Mid(GetDrValue(pDrZSoft, "ZNApp26"), 14, 1) = "Y")     ' Advice Master
                    vpMod2615 = (Mid(GetDrValue(pDrZSoft, "ZNApp26"), 15, 1) = "Y")     ' Scan Consent for Acupuncture Treatment
                    vpMod2616 = (Mid(GetDrValue(pDrZSoft, "ZNApp26"), 16, 1) = "Y")     ' Inventory/ Medication In / Out
                    vpMod2617 = (Mid(GetDrValue(pDrZSoft, "ZNApp26"), 17, 1) = "Y")     ' Queue Ticket
                    vpMod2618 = (Mid(GetDrValue(pDrZSoft, "ZNApp26"), 18, 1) = "Y")     ' Operations Enquiry
                    vpMod2619 = (Mid(GetDrValue(pDrZSoft, "ZNApp26"), 19, 1) = "Y")     ' Batch Billing
                    vpMod2620 = (Mid(GetDrValue(pDrZSoft, "ZNApp26"), 20, 1) = "Y")     ' Medication Expiry Date
                    vpMod2621 = (Mid(GetDrValue(pDrZSoft, "ZNApp26"), 21, 1) = "Y")     ' Setup
                End If

                ' 29 Z-LOGISTIC
                ' ==============
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp29")) <> "" Then
                    vpMod2901 = (Mid(GetDrValue(pDrZSoft, "ZNApp29"), 1, 1) = "Y")      ' ZLogistic Main
                    vpMod2902 = (Mid(GetDrValue(pDrZSoft, "ZNApp29"), 2, 1) = "Y")      ' Job Master
                    vpMod2903 = (Mid(GetDrValue(pDrZSoft, "ZNApp29"), 3, 1) = "Y")      ' Service Chit
                    vpMod2904 = (Mid(GetDrValue(pDrZSoft, "ZNApp29"), 4, 1) = "Y")      ' Vehicle Master
                    vpMod2905 = (Mid(GetDrValue(pDrZSoft, "ZNApp29"), 5, 1) = "Y")      ' Vehicle Sub Master
                    vpMod2906 = (Mid(GetDrValue(pDrZSoft, "ZNApp29"), 6, 1) = "Y")      ' Vehicle Type
                    vpMod2907 = (Mid(GetDrValue(pDrZSoft, "ZNApp29"), 7, 1) = "Y")      ' Driver Master
                    vpMod2908 = (Mid(GetDrValue(pDrZSoft, "ZNApp29"), 8, 1) = "Y")      ' Job Type
                    vpMod2909 = (Mid(GetDrValue(pDrZSoft, "ZNApp29"), 9, 1) = "Y")      ' Job Sub Type'

                    '[SEN]

                    vpMod2910 = (Mid(GetDrValue(pDrZSoft, "ZNApp29"), 10, 1) = "Y")   'Order Confirmation
                    vpMod2911 = (Mid(GetDrValue(pDrZSoft, "ZNApp29"), 11, 1) = "Y")   'Vehicle Availability Enquery
                    vpMod2912 = (Mid(GetDrValue(pDrZSoft, "ZNApp29"), 12, 1) = "Y")   'Service Chit Enquery
                    vpMod2913 = (Mid(GetDrValue(pDrZSoft, "ZNApp29"), 13, 1) = "Y")   'Service Chit Control
                    vpMod2914 = (Mid(GetDrValue(pDrZSoft, "ZNApp29"), 14, 1) = "Y")   'Operational Reports
                    vpMod2915 = (Mid(GetDrValue(pDrZSoft, "ZNApp29"), 15, 1) = "Y")   'Bill Schedule
                    vpMod2916 = (Mid(GetDrValue(pDrZSoft, "ZNApp29"), 16, 1) = "Y")   'Country & State
                    vpMod2917 = (Mid(GetDrValue(pDrZSoft, "ZNApp29"), 17, 1) = "Y")   'City
                    vpMod2918 = (Mid(GetDrValue(pDrZSoft, "ZNApp29"), 18, 1) = "Y")   'Port
                    vpMod2919 = (Mid(GetDrValue(pDrZSoft, "ZNApp29"), 19, 1) = "Y")   'Commodity
                    vpMod2920 = (Mid(GetDrValue(pDrZSoft, "ZNApp29"), 20, 1) = "Y")   'Client Quotation
                    vpMod2921 = (Mid(GetDrValue(pDrZSoft, "ZNApp29"), 21, 1) = "Y")   'Supplier Quotation
                    vpMod2922 = (Mid(GetDrValue(pDrZSoft, "ZNApp29"), 22, 1) = "Y")   'Charges
                    vpMod2923 = (Mid(GetDrValue(pDrZSoft, "ZNApp29"), 23, 1) = "Y")   'Move Type
                    vpMod2924 = (Mid(GetDrValue(pDrZSoft, "ZNApp29"), 24, 1) = "Y")   'Contact Master
                    vpMod2925 = (Mid(GetDrValue(pDrZSoft, "ZNApp29"), 25, 1) = "Y")   'Job Order

                    '[/SEN]

                    vpMod2926 = (Mid(GetDrValue(pDrZSoft, "ZNApp29"), 26, 1) = "Y")  'Vehicle Scheduling
                    vpMod2927 = (Mid(GetDrValue(pDrZSoft, "ZNApp29"), 27, 1) = "Y")  'Job Enquiry
                End If

                ' 30 Z-PROPERTY
                ' ==============
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp30")) <> "" Then
                    vpMod3001 = (Mid(GetDrValue(pDrZSoft, "ZNApp30"), 1, 1) = "Y")      ' ZProperty Main
                    vpMod3002 = (Mid(GetDrValue(pDrZSoft, "ZNApp30"), 2, 1) = "Y")      ' Property Master
                    vpMod3003 = (Mid(GetDrValue(pDrZSoft, "ZNApp30"), 3, 1) = "Y")      ' Tenancy Agmt
                    vpMod3004 = (Mid(GetDrValue(pDrZSoft, "ZNApp30"), 4, 1) = "Y")      ' Bill Schedule
                End If

                ' 31 Z-COURSE
                ' ==============
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp31")) <> "" Then
                    vpMod3101 = (Mid(GetDrValue(pDrZSoft, "ZNApp31"), 1, 1) = "Y")      ' ZCourse Main
                    vpMod3102 = (Mid(GetDrValue(pDrZSoft, "ZNApp31"), 2, 1) = "Y")      ' 
                    vpMod3103 = (Mid(GetDrValue(pDrZSoft, "ZNApp31"), 3, 1) = "Y")      ' 
                    vpMod3104 = (Mid(GetDrValue(pDrZSoft, "ZNApp31"), 4, 1) = "Y")      ' 
                    vpMod3105 = (Mid(GetDrValue(pDrZSoft, "ZNApp31"), 5, 1) = "Y")      ' 
                    vpMod3106 = (Mid(GetDrValue(pDrZSoft, "ZNApp31"), 6, 1) = "Y")      ' 
                    vpMod3107 = (Mid(GetDrValue(pDrZSoft, "ZNApp31"), 7, 1) = "Y")      ' 
                    vpMod3108 = (Mid(GetDrValue(pDrZSoft, "ZNApp31"), 8, 1) = "Y")      ' 
                End If

                ' 32 Z-PEST
                ' ==============
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp32")) <> "" Then
                    vpMod3201 = (Mid(GetDrValue(pDrZSoft, "ZNApp32"), 1, 1) = "Y") 'Zpest MAIN
                    vpMod3202 = (Mid(GetDrValue(pDrZSoft, "ZNApp32"), 2, 1) = "Y")
                    vpMod3203 = (Mid(GetDrValue(pDrZSoft, "ZNApp32"), 3, 1) = "Y")
                    vpMod3204 = (Mid(GetDrValue(pDrZSoft, "ZNApp32"), 4, 1) = "Y")
                    vpMod3205 = (Mid(GetDrValue(pDrZSoft, "ZNApp32"), 5, 1) = "Y")
                    vpMod3206 = (Mid(GetDrValue(pDrZSoft, "ZNApp32"), 6, 1) = "Y")
                    vpMod3207 = (Mid(GetDrValue(pDrZSoft, "ZNApp32"), 7, 1) = "Y")
                    vpMod3208 = (Mid(GetDrValue(pDrZSoft, "ZNApp32"), 8, 1) = "Y")
                    vpMod3209 = (Mid(GetDrValue(pDrZSoft, "ZNApp32"), 9, 1) = "Y")
                    vpMod3210 = (Mid(GetDrValue(pDrZSoft, "ZNApp32"), 10, 1) = "Y")
                    vpMod3211 = (Mid(GetDrValue(pDrZSoft, "ZNApp32"), 11, 1) = "Y")
                    vpMod3212 = (Mid(GetDrValue(pDrZSoft, "ZNApp32"), 12, 1) = "Y")
                End If

                ' 33 I-EATS (Catering & GENERAL Setup)
                ' ==============
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp33")) <> "" Then
                    vpMod3301 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 1, 1) = "Y") 'IEats MAIN
                    vpMod3302 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 2, 1) = "Y") 'Order Confirmation
                    vpMod3303 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 3, 1) = "Y") ' Billing
                    vpMod3304 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 4, 1) = "Y") 'Receipt
                    vpMod3305 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 5, 1) = "Y") 'Central Kitchen Module
                    vpMod3306 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 6, 1) = "Y") 'PO
                    vpMod3307 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 7, 1) = "Y") 'Delivery Schedule
                    vpMod3308 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 8, 1) = "Y") 'Setup Item Menu
                    vpMod3309 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 9, 1) = "Y") 'Setup Kitchen
                    vpMod3310 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 10, 1) = "Y") 'Setup Menu
                    vpMod3311 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 11, 1) = "Y") 'Setup Item
                    vpMod3312 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 12, 1) = "Y") 'Setup Item Category
                    vpMod3313 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 13, 1) = "Y") 'Setup Item Group
                    vpMod3314 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 14, 1) = "Y") 'Setup Meal Type
                    vpMod3315 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 15, 1) = "Y") 'Setup Recipe
                    vpMod3316 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 16, 1) = "Y") 'Setup Vehicle
                    vpMod3317 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 17, 1) = "Y") 'Catering - Operation Reports
                    vpMod3318 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 18, 1) = "Y") 'Kitchen Schedule  '[jiancheng] 20131226 ST201312-235
                    vpMod3319 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 19, 1) = "Y") 'Packing List 
                    vpMod3320 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 20, 1) = "Y") 'Vehicle Scheduling 
                    vpMod3321 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 21, 1) = "Y") 'Vehicle Allocation
                    vpMod3322 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 22, 1) = "Y") 'I-Eats Module Setup
                    vpMod3323 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 23, 1) = "Y") 'Link to Google Calendar
                    vpMod3324 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 24, 1) = "Y") 'Web Attract
                    vpMod3325 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 25, 1) = "Y") 'Kitchen with Singular Orders
                    vpMod3326 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 26, 1) = "Y") 'Company Module
                    vpMod3327 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 27, 1) = "Y") 'Person Module
                    vpMod3328 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 28, 1) = "Y") 'Order Summary
                    vpMod3329 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 29, 1) = "Y") 'Suspend Delivery
                    vpMod3330 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 30, 1) = "Y") 'Order Summary - Centerlise
                    vpMod3331 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 31, 1) = "Y") 'Menu Group Category
                    vpMod3332 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 32, 1) = "Y") 'Setup - Occasion '[jimmy] 201512-38
                    vpMod3333 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 33, 1) = "Y") 'Post To Web '[jimmy] 201512-43
                    vpMod3334 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 34, 1) = "Y") 'Delivery Planning
                    vpMod3335 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 35, 1) = "Y")
                    vpMod3336 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 36, 1) = "Y")
                    vpMod3337 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 37, 1) = "Y") 'Allow Consolidate General - Deliver Planning
                    vpMod3338 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 38, 1) = "Y") 'Generate Service Charges
                    vpMod3339 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 39, 1) = "Y") 'Import Excel
                    vpMod3340 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 40, 1) = "Y") 'Export Excel 
                    vpMod3341 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 41, 1) = "Y") 'Order Information Panel
                    vpMod3342 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 42, 1) = "Y") 'Setup - Voucher
                    vpMod3343 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 43, 1) = "Y") 'Order Information Panel - Food Cost
                    vpMod3344 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 44, 1) = "Y") 'Order Use Company Group Prefix
                    vpMod3345 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 45, 1) = "Y") 'Preparation Schedule
                    vpMod3346 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 46, 1) = "Y") 'Setup - Section Type
                    vpMod3347 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 47, 1) = "Y") 'Scheduler Assign Kitchen
                    vpMod3348 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 48, 1) = "Y") 'Wage Type
                    vpMod3349 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 49, 1) = "Y") 'Menu Wage
                    vpMod3350 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 50, 1) = "Y") 'Delivery Wage
                    vpMod3351 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 51, 1) = "Y") 'Item Properties Setup
                    vpMod3352 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 52, 1) = "Y") 'Enquiry Packed Orders
                    vpMod3353 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 53, 1) = "Y") 'Delivery Submmision
                    vpMod3354 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 54, 1) = "Y") 'Cafetaria Package
                    vpMod3355 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 55, 1) = "Y") 'Cafetaria
                    vpMod3356 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 56, 1) = "Y") 'Order Accompany Item Setup
                    vpMod3357 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 57, 1) = "Y") 'Enable Simple Discount Button
                    vpMod3358 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 58, 1) = "Y") 'Order Confirmation F7 Email
                    vpMod3359 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 59, 1) = "Y") 'Menu Multi Price
                    vpMod3360 = (Mid(GetDrValue(pDrZSoft, "ZNApp33"), 60, 1) = "Y") 'Cafetaria - Operation Reports
                End If

                ' 33MS I-EATS (Meal Supply)  [leehk] 20150507 ST201505-046
                ' ==============
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp33Meal")) <> "" Then
                    vpMod33MS01 = (Mid(GetDrValue(pDrZSoft, "ZNApp33Meal"), 1, 1) = "Y")
                    vpMod33MS02 = (Mid(GetDrValue(pDrZSoft, "ZNApp33Meal"), 2, 1) = "Y")  'Meal Contract for Supply Location
                    vpMod33MS03 = (Mid(GetDrValue(pDrZSoft, "ZNApp33Meal"), 3, 1) = "Y")  'Meal Daily Preparation Order
                    vpMod33MS04 = (Mid(GetDrValue(pDrZSoft, "ZNApp33Meal"), 4, 1) = "Y")  'Meal Packing List
                    vpMod33MS05 = (Mid(GetDrValue(pDrZSoft, "ZNApp33Meal"), 5, 1) = "Y")  'Meal Supply-Operations Report
                    vpMod33MS06 = (Mid(GetDrValue(pDrZSoft, "ZNApp33Meal"), 6, 1) = "Y")  'Meal Supply Setup
                    vpMod33MS07 = (Mid(GetDrValue(pDrZSoft, "ZNApp33Meal"), 7, 1) = "Y")  'Meal Daily Enquiry
                    vpMod33MS08 = (Mid(GetDrValue(pDrZSoft, "ZNApp33Meal"), 8, 1) = "Y")  'Meal Packing Setup
                    vpMod33MS09 = (Mid(GetDrValue(pDrZSoft, "ZNApp33Meal"), 9, 1) = "Y")  'Revise Meal
                    vpMod33MS10 = (Mid(GetDrValue(pDrZSoft, "ZNApp33Meal"), 10, 1) = "Y")  'Meal Pricing List By Branch
                End If
                ' 33MS I-EATS (Tingkat)  [leehk] 20150507 ST201505-046
                ' ==============
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp33Tk")) <> "" Then
                    vpMod33TK01 = (Mid(GetDrValue(pDrZSoft, "ZNApp33TK"), 1, 1) = "Y")
                    vpMod33TK02 = (Mid(GetDrValue(pDrZSoft, "ZNApp33TK"), 2, 1) = "Y")  'Tingkat Supply Contract
                    vpMod33TK03 = (Mid(GetDrValue(pDrZSoft, "ZNApp33TK"), 3, 1) = "Y")  'Tingkat Daily Preparation Order
                    vpMod33TK04 = (Mid(GetDrValue(pDrZSoft, "ZNApp33TK"), 4, 1) = "Y")  'Tingkat Packing List
                    vpMod33TK05 = (Mid(GetDrValue(pDrZSoft, "ZNApp33TK"), 5, 1) = "Y")  'Tingkat-Operations Report
                    vpMod33TK06 = (Mid(GetDrValue(pDrZSoft, "ZNApp33TK"), 6, 1) = "Y")  'Tingkat Setup
                    vpMod33TK07 = (Mid(GetDrValue(pDrZSoft, "ZNApp33TK"), 7, 1) = "Y")  'Tingkat Order Contract
                    vpMod33TK08 = (Mid(GetDrValue(pDrZSoft, "ZNApp33TK"), 8, 1) = "Y")  'Tingkat Cooking Schedule
                    vpMod33TK09 = (Mid(GetDrValue(pDrZSoft, "ZNApp33TK"), 9, 1) = "Y")  'Tingkat Packing
                    vpMod33TK10 = (Mid(GetDrValue(pDrZSoft, "ZNApp33TK"), 10, 1) = "Y")  'Tingkat Delivery
                    vpMod33TK11 = (Mid(GetDrValue(pDrZSoft, "ZNApp33TK"), 11, 1) = "Y")  'Tingkat Operation Enquiry
                    vpMod33TK12 = (Mid(GetDrValue(pDrZSoft, "ZNApp33TK"), 12, 1) = "Y")  'Tingkat Report
                    vpMod33TK13 = (Mid(GetDrValue(pDrZSoft, "ZNApp33TK"), 13, 1) = "Y")  'Tingkat Enquiry
                    vpMod33TK14 = (Mid(GetDrValue(pDrZSoft, "ZNApp33TK"), 14, 1) = "Y")  'Tingkat Delivery Charges
                    vpMod33TK15 = (Mid(GetDrValue(pDrZSoft, "ZNApp33TK"), 15, 1) = "Y")  'Tingkat Packing Method
                    vpMod33TK16 = (Mid(GetDrValue(pDrZSoft, "ZNApp33TK"), 16, 1) = "Y")  'Tingkat Menu Group Setup
                    vpMod33TK17 = (Mid(GetDrValue(pDrZSoft, "ZNApp33TK"), 17, 1) = "Y")  'Tingkat Start Date Setup
                    vpMod33TK18 = (Mid(GetDrValue(pDrZSoft, "ZNApp33TK"), 18, 1) = "Y")  'Tingkat Daily Food Setup
                    vpMod33TK19 = (Mid(GetDrValue(pDrZSoft, "ZNApp33TK"), 19, 1) = "Y")  'Tingkat Planning
                    vpMod33TK20 = (Mid(GetDrValue(pDrZSoft, "ZNApp33TK"), 20, 1) = "Y")  'Tingkat Contract Summary
                    vpMod33TK21 = (Mid(GetDrValue(pDrZSoft, "ZNApp33TK"), 21, 1) = "Y")  'Tingkat Termination Reason
                    vpMod33TK22 = (Mid(GetDrValue(pDrZSoft, "ZNApp33TK"), 22, 1) = "Y")  'Import Excel Tingkat Contract
                End If

                ' 33 I-EATS
                ' ==============
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp34")) <> "" Then
                    vpMod3401 = (Mid(GetDrValue(pDrZSoft, "ZNApp34"), 1, 1) = "Y") 'Allow to Post to Sub Company: Company/Person
                    vpMod3402 = (Mid(GetDrValue(pDrZSoft, "ZNApp34"), 2, 1) = "Y") 'Allow to Post to Sub Company: Staff
                    vpMod3403 = (Mid(GetDrValue(pDrZSoft, "ZNApp34"), 3, 1) = "Y") 'Allow to Post to Sub Company: ZSERVICE Billing
                    vpMod3404 = (Mid(GetDrValue(pDrZSoft, "ZNApp34"), 4, 1) = "Y") 'Share Main Company Stock on Invoice
                    vpMod3405 = (Mid(GetDrValue(pDrZSoft, "ZNApp34"), 5, 1) = "Y") 'Auto Billing for Stock Withdraw
                End If

                ' 35 Auto Bid
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp35")) <> "" Then
                    vpMod3501 = (Mid(GetDrValue(pDrZSoft, "ZNApp35"), 1, 1) = "Y") 'Auto Bidding Main                    
                End If

                ' 36 Auto Notification
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp36")) <> "" Then
                    vpMod3601 = (Mid(GetDrValue(pDrZSoft, "ZNApp36"), 1, 1) = "Y") 'Notification                    
                    vpMod3602 = (Mid(GetDrValue(pDrZSoft, "ZNApp36"), 2, 1) = "Y") 'HP Apps Notification                    
                    vpMod3603 = (Mid(GetDrValue(pDrZSoft, "ZNApp36"), 3, 1) = "Y") 'Apps Notification Master               
                    vpMod3604 = (Mid(GetDrValue(pDrZSoft, "ZNApp36"), 4, 1) = "Y") 'Insurance Apps Notification                    
                    vpMod3605 = (Mid(GetDrValue(pDrZSoft, "ZNApp36"), 5, 1) = "Y") 'LU Apps Notification                    
                    vpMod3606 = (Mid(GetDrValue(pDrZSoft, "ZNApp36"), 6, 1) = "Y") 'Floor Apps Notification     
                    vpMod3607 = (Mid(GetDrValue(pDrZSoft, "ZNApp36"), 7, 1) = "Y") 'Notification Master
                    vpMod3608 = (Mid(GetDrValue(pDrZSoft, "ZNApp36"), 8, 1) = "Y") 'Notification Setup
                End If

                ' 37 Business Intelligence
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp37")) <> "" Then
                    vpMod3701 = (Mid(GetDrValue(pDrZSoft, "ZNApp37"), 1, 1) = "Y") 'BI - Sales Quotation       
                    vpMod3702 = (Mid(GetDrValue(pDrZSoft, "ZNApp37"), 2, 1) = "Y")
                    vpMod3703 = (Mid(GetDrValue(pDrZSoft, "ZNApp37"), 3, 1) = "Y")
                    vpMod3704 = (Mid(GetDrValue(pDrZSoft, "ZNApp37"), 4, 1) = "Y")
                    vpMod3705 = (Mid(GetDrValue(pDrZSoft, "ZNApp37"), 5, 1) = "Y")
                    vpMod3706 = (Mid(GetDrValue(pDrZSoft, "ZNApp37"), 6, 1) = "Y")
                    vpMod3707 = (Mid(GetDrValue(pDrZSoft, "ZNApp37"), 7, 1) = "Y")
                    vpMod3708 = (Mid(GetDrValue(pDrZSoft, "ZNApp37"), 8, 1) = "Y")
                    vpMod3709 = (Mid(GetDrValue(pDrZSoft, "ZNApp37"), 9, 1) = "Y")
                    vpMod3710 = (Mid(GetDrValue(pDrZSoft, "ZNApp37"), 10, 1) = "Y")
                    vpMod3711 = (Mid(GetDrValue(pDrZSoft, "ZNApp37"), 11, 1) = "Y")
                End If
                ' 38 ZGraph
                If cls00Regional.Nothing_toString(GetDrValue(pDrZSoft, "ZNApp38")) <> "" Then
                    vpMod3801 = (Mid(GetDrValue(pDrZSoft, "ZNApp38"), 1, 1) = "Y") 'Chart_Main       
                    vpMod3802 = (Mid(GetDrValue(pDrZSoft, "ZNApp38"), 2, 1) = "Y") ' Chart_Property
                    vpMod3803 = (Mid(GetDrValue(pDrZSoft, "ZNApp38"), 3, 1) = "Y") ' Chart_Type
                End If

            Catch ex As Exception
                MsgBox("z00KeyRead.<Modules> " & ex.Message)
            End Try
        End With
    End Sub

End Class
