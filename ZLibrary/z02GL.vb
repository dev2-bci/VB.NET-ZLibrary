Option Explicit On

Imports System.Data.SqlClient
Imports System.Windows.Forms
Imports Z02Sales
Imports Z02Payable
Imports z02Jrnv
Imports Z02Recv
Imports z02Payv

Public Class z02GL

#Region "VARIABLES"
    ' Variable for GoGL Description
    ' Variable naming: 'Header'+'GoGL'+'Detail'
    Public vppJrnvGoGLJrnv As String
    Public vppJrnvGoGLDist As String
    Public vppJrnvGOGLApin As String
    Public vppJrnvGoGLApld As String
    Public vppJrnvGoGLGsti As String

    Public vppPayvGoGLPayv As String
    Public vppPayvGoGLDist As String
    Public vppPayvGOGLApin As String
    Public vppPAYVGoGLApld As String
    Public vppPayvGoGLGsti As String
    Public vppPayvGoGLVepu As String
    Public vppPayvGoGLVesl As String
    Public vppPayvGoGLVecm As String
    Public vppPayvGoGLVest As String
    Public vppRecvGoGLRecv As String
    Public vppRecvGoGLDist As String
    Public vppRecvGoGLArin As String
    Public vppRecvGoGLArld As String
    Public vppRecvGoGLGsto As String
    Public vppRecvGoGLVepu As String
    Public vppRecvGoGLVesl As String
    Public vppRecvGoGLVecm As String
    Public vppRecvGoGLVest As String

    Public vppPayvDescVEST As String

    Public vppArinGoGLArin As String
    Public vppArinGoGLDist As String
    Public vppArinGoGLStck As String
    Public vppArinGoGLGsto As String

    Public vppApinGoGLApin As String
    Public vppApinGoGLDist As String
    Public vppApinGoGLGrnt As String
    Public vppApinGoGLGsti As String
#End Region

    ''pPrompt For now no Use , just put for future may request and easy for changes without changing related exe
    Public Function pFAction(ByVal pCode As String, ByVal pAction As String, ByVal pModule As String, ByVal pPrompt As Boolean)
        pFAction = False
        Try
            Select Case pModule.ToUpper
                Case "APIN"
                    If pAction = "U" Then
                        If vppApinUpdateFAction Like "*GOGL*" And vpSec0205GlGo Then m02Payable_GOGL(pCode, False)
                    Else
                        If vppApinReverseFAction Like "*UNGL*" And vpSec0205GlUnGo Then Call m02Payable_UNGOGL(pCode, False)
                    End If

                Case "ARIN"
                    If pAction = "U" Then
                        If vppArinUpdateFAction Like "*GOGL*" And vpSec0205GlGo Then Call m02sales_GOGL(pCode, False)
                    Else
                        If vppArinReverseFAction Like "*UNGL*" And vpSec0205GlUnGo Then Call M02SALES_UNGOGL(pCode, False)
                    End If

                Case "JRNV"
                    If pAction = "U" Then
                        If vppJrnvUpdateFAction Like "*GOGL*" And vpSec0205GlGo Then Call m02Jrnv_GLGo(pCode, True)
                    Else
                        If vppJrnvReverseFAction Like "*UNGL*" And vpSec0205GlUnGo Then Call m02Jrnv_GLUNGO(pCode, True)
                    End If

                Case "RECV"
                    If pAction = "U" Then
                        If vppRecvUpdateFAction Like "*GOGL*" And vpSec0205GlGo Then Call cls02Recv.m02Recv_GOGL(pCode, True)
                        If vppRecvUpdateFAction Like "*BANK*" And vpSec0205BankIn Then Call cls02Recv.m02Recv_BankIn(pCode, True)
                    Else
                        If vppRecvReverseFAction Like "*UNGL*" And vpSec0205GlUnGo Then Call cls02Recv.m02Recv_UNGLGO(pCode, True)
                        If vppRecvReverseFAction Like "*BANK*" And vpSec0205BankOut Then Call cls02Recv.m02Recv_BankOut(pCode, True)
                    End If

                Case "PAYV"
                    If pAction = "U" Then
                        If vppPayvUpdateFAction Like "*GOGL*" And vpSec0205GlGo Then Call m02payv_GOGL(pCode, True)
                        If vppPayvUpdateFAction Like "*BANK*" And vpSec0205BankIn Then Call M02PAYV_BANKOUT(pCode, True)
                    Else
                        If vppPayvReverseFAction Like "*UNGL*" And vpSec0205GlUnGo Then Call M02PAYV_UNGOGL(pCode, True)
                        If vppPayvReverseFAction Like "*BANK*" And vpSec0205BankOut Then Call M02PAYV_BANKIN(pCode, True)
                    End If

            End Select
            pFAction = True

        Catch ex As Exception
            Throw ex
        End Try

    End Function

    Private Function m02Sales_CheckStockOnHand(ByVal strVoucherNumber As String, ByRef pStockID As String) As Boolean
        m02Sales_CheckStockOnHand = False
        Dim dsLocation, dsOnHand, dsStkLoca, dsDet, dsStock As New DataSet
        Dim dv As DataView, dt As DataTable
        Try
            dsDet = cls00Connection.getDataSet("select * from m02SalesDet where SubCode='STCK' and VoucherNumber='" & cls00Regional.String_Filter(strVoucherNumber) & "'")
            If RowCount(dsDet) <= 0 Then
                m02Sales_CheckStockOnHand = True
                Exit Function
            End If

            dsLocation = cls00Connection.getDataSet("select location from m14Location  order by seq")
            If RowCount(dsLocation) <= 0 Then
                Throw New Exception("There no warehouse")
                Exit Function

            End If
            Dim qty As Decimal, isEngouh As Boolean
            For i = 0 To RowCount(dsDet) - 1
                qty = Val(GetDsValue(dsDet, "Quantity", i))
                If qty > 0 Then
                    isEngouh = False
                    dsOnHand = cls00Connection.getDataSet(" SELECT ONHAND,Location,StkLoca,code  FROM m14StockOnhand WHERE STOCKID='" & cls00Regional.String_Filter(GetDsValue(dsDet, "RefType", i)) & "'")
                    If RowCount(dsOnHand) <= 0 Then Exit Function
                    For j = 0 To RowCount(dsLocation) - 1
                        dsStkLoca = cls00Connection.getDataSet("select StkLoca from m14StkLoca where Location='" & cls00Regional.String_Filter(GetDsValue(dsLocation, "location", j)) & "'  order by Sequence")
                        If RowCount(dsStkLoca) > 0 Then
                            For k = 0 To RowCount(dsStkLoca) - 1
                                dv = dsOnHand.Tables(0).DefaultView
                                dv.RowFilter = "Location='" & cls00Regional.String_Filter(GetDsValue(dsLocation, "Location", j)) & "' and StkLoca='" & cls00Regional.String_Filter(GetDsValue(dsStkLoca, "StkLoca", k)) & "'"
                                dt = dv.ToTable
                                If dt.Rows.Count > 0 Then
                                    If Val(dt.Rows(0)!OnHand & "") >= qty Then
                                        isEngouh = True
                                        GoTo NextRec
                                    Else
                                        qty = qty - Val(dt.Rows(0)!OnHand & "")
                                    End If
                                End If
                            Next
                        End If
                    Next
                    If isEngouh = False Then
                        pStockID = GetDsValue(dsDet, "RefType", i)
                        Exit Function
                    End If
                End If
NextRec:
            Next

            m02Sales_CheckStockOnHand = True

        Catch ex As Exception
            Throw ex
        Finally
            dsLocation.Dispose()
            dsOnHand.Dispose()
            dsStkLoca.Dispose()
            dsDet.Dispose()
            dsStock.Dispose()
        End Try
    End Function

    Public Function UpdateCheck(ByVal vDocumentNo As String, ByVal vModCode As String, Optional ByRef vErrorCode As String = "") As Boolean
        UpdateCheck = False
        Dim pHeader As String = ""
        Dim pDetail As String = ""
        Dim pErrorCode As String
        Dim pSql As String
        Dim pDsHeader As DataSet
        Dim pDsDetail As DataSet
        pErrorCode = "PASS"

        Select Case vModCode
            Case "APIN"
                pHeader = "m02payable"
                pDetail = "m02payabledet"
            Case "ARIN"
                pHeader = "m02sales"
                pDetail = "m02salesdet"
            Case "PAYV"
                pHeader = "m02payv"
                pDetail = "m02payvdet"
            Case "RECV"
                pHeader = "m02recv"
                pDetail = "m02recvdet"
            Case "JRNV"
                pHeader = "m02jrnv"
                pDetail = "m02jrnvdet"
        End Select

        Try
            ' Check if the document status is OPEN
            pSql = "SELECT * FROM " & pHeader & " WHERE VoucherNumber = '" & vDocumentNo & "' "
            pDsHeader = cls00Connection.getDataSet(pSql, vpConnStr)

            If pDsHeader.Tables(0).Rows.Count <= 0 Then
                pErrorCode = "EOF"
                GoTo END_OF_CHECK
            Else
                If UCase(pDsHeader.Tables(0).Rows(0)!PostStatus.ToString) <> "O" Then
                    pErrorCode = "DO"
                    GoTo END_OF_CHECK
                End If
            End If

            'ST201206-105 PAUL SAID HE NEED TO AMEND THD DOCUMENT HEADER LEDGERCODE SUBLEDGERCODE FROM BANKID SETUP LEDGER/SUB ONLY RECV/PAYV
            Select Case vModCode
                Case "PAYV", "RECV"
                    Dim HeaderLedger As New DataSet
                    HeaderLedger = cls00Connection.getDataSet("SELECT LedgerCode,SubLedgerCode FROM M02BANK WHERE BankId='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "bankid")) & "'")
                    If RowCount(HeaderLedger) > 0 Then
                        If cls00Connection.UpdateData("Update " & pHeader & " set LedgerCode='" & cls00Regional.String_Filter(GetDsValue(HeaderLedger, "LedgerCode")) & "',SubLedgerCode='" & cls00Regional.String_Filter(GetDsValue(HeaderLedger, "SubLedgerCode")) & "' WHERE VOUCHERNUMBER='" & cls00Regional.String_Filter(vDocumentNo) & "' ", vpRecordsAffected) = False Then
                            Throw New Exception("AMEND HEADER LEDGER CODE ERROR !")
                        End If
                    End If
                    HeaderLedger.Clear()
                    HeaderLedger.Dispose()
            End Select


            ' Delete detail where SUB or Ledger COde is empty
            pSql = "DELETE FROM " & pDetail & " WHERE VoucherNumber = '" & vDocumentNo & "' " _
                 & "AND (LedgerCode IS NULL OR LedgerCode = '') "

            Select Case vModCode
                Case "JRNV"
                    pSql = pSql & "AND (Sub IS NULL OR Sub = '') "
                Case Else
                    pSql = pSql & "AND (SubCode IS NULL OR SubCode = '') "
            End Select

            If cls00Connection.UpdateData(pSql, vpConnStr) = False Then
                Throw New Exception("Error Deleting Records for LedgerCode with NULL Values")
            End If

            ' Check if the document has detail
            pSql = "SELECT * FROM " & pDetail & " WHERE VoucherNumber = '" & vDocumentNo & "'"
            pDsDetail = cls00Connection.getDataSet(pSql, vpConnStr)

            If pDsDetail.Tables(0).Rows.Count <= 0 Then
                pErrorCode = "ND"
                GoTo END_OF_CHECK
            End If

            ' Make the data equal
            Call UpdateHeader(vDocumentNo, vModCode)

            If vModCode = "JRNV" Then GoTo LedgerCode_Detail

            ' Check If ZWHEELS Data has empty Stock ID
            pSql = "SELECT * FROM " & pDetail & " WHERE VoucherNumber = '" & vDocumentNo & "' AND RefType = '' AND " &
                "(SubCode = 'VEIP' OR SubCode = 'VEIS' OR SubCode = 'VEST' OR SubCode = 'VECM' OR SubCode = 'VEPU' OR SubCode = 'VESL') "
            pDsDetail = cls00Connection.getDataSet(pSql, vpConnStr)

            If pDsDetail.Tables(0).Rows.Count > 0 Then
                pErrorCode = "VR"
                GoTo END_OF_CHECK
            End If

            ' Check if the document's LedgerCode + SubLedgerCode in ChartOfAccounts, using Left Outer Join
            ' Check null for voucher's sub ledger, payv or recv may have null sub ledgers
            pSql = "SELECT B.LedgerCode FROM " & pHeader & " A LEFT OUTER JOIN m02ChartOfAccounts B ON A.LedgerCode = B.LedgerCode AND ISNULL(A.SubLedgerCode,'')=B.SubLedgerCode " &
                    "WHERE A.VoucherNumber = '" & vDocumentNo & "' AND B.LedgerCode IS NULL "

            pDsHeader = cls00Connection.getDataSet(pSql, vpConnStr)

            If pDsHeader.Tables(0).Rows.Count > 0 Then
                pErrorCode = "HL"
                GoTo END_OF_CHECK
            End If

LedgerCode_Detail:
            ' Check if the Detail's LedgerCode+SubLedger in ChartOfAccounts using LEFT OUTER JOIN
            ' Check null for voucher's sub ledger, payv or recv may have null sub ledgers
            Select Case vModCode
                Case "JRNV"
                    pSql = "SELECT B.LedgerCode FROM " & pDetail & " A LEFT OUTER JOIN m02ChartOfAccounts B ON " _
                    & "A.LedgerCode = B.LedgerCode AND ISNULL(A.SubLedgerCode,'') = B.SubLedgerCode WHERE " _
                    & "A.VoucherNumber = '" & vDocumentNo & "' AND (B.LedgerCode IS NULL AND A.Sub <> 'LINE') "
                Case Else
                    pSql = "SELECT B.LedgerCode FROM " & pDetail & " A LEFT OUTER JOIN m02ChartOfAccounts B ON " _
                    & "A.LedgerCode = B.LedgerCode AND ISNULL(A.SubLedgerCode,'') = B.SubLedgerCode WHERE " _
                    & "A.VoucherNumber = '" & vDocumentNo & "' AND (B.LedgerCode IS NULL AND A.SubCode <> 'LINE') "
            End Select
            pDsDetail = cls00Connection.getDataSet(pSql, vpConnStr)

            If pDsDetail.Tables(0).Rows.Count > 0 Then
                pErrorCode = "DL"
                GoTo END_OF_CHECK
            End If

            ' If from receipt module, check the 4 parameters for HP Installment + the Sub Ledger
            If vModCode = "RECV" Then
                If UpdateCheck_Recv_HP(vDocumentNo) = False Then
                    pErrorCode = "DL"
                    GoTo END_OF_CHECK
                End If
            End If

Currency_Check:
            Select Case vModCode
                Case "APIN"
                Case "ARIN"
                    pSql = "SELECT * FROM " & pHeader & " WHERE VoucherNumber = '" & vDocumentNo & "' " _
                         & "AND (ValueOriginal <> ValueBase OR GstOriginal <> GstBase) " _
                         & "AND Currency = '" & cls00Regional.String_Filter(vppCurrBase) & "' "
                    pDsHeader = cls00Connection.getDataSet(pSql, vpConnStr)

                    If pDsHeader.Tables(0).Rows.Count > 0 Then
                        pErrorCode = "CR"
                        GoTo END_OF_CHECK
                    End If

                Case "PAYV"
                Case "RECV"
                Case "JRNV"
            End Select

Qty_Check:
            If vModCode = "ARIN" Then

                ''Stock 
                If vppAutoDeductStock Then
                    Dim pStockID As String = ""
                    If m02Sales_CheckStockOnHand(vDocumentNo, pStockID) = False Then
                        pErrorCode = "NQ"
                        GoTo END_OF_CHECK
                    End If
                Else

                    Dim SQL As String = ""
                    SQL = " Select RefType , SalesDet.Quantity , B.ONHAND , SalesDet.VoucherNumber, Stk, stkType   From ( 
	                    Select Reftype , ItemCode , CostCode , Sum(Quantity)  Quantity , VoucherNumber, Stk, stkType  From 
	                    (
		                    --Normal Stock
		                    Select Reftype , ItemCode , CostCode , Quantity  , VoucherNumber,'' stk,'stk' stkType  From m02SalesDet A  
		                    Left Outer Join  m14Stock B on A.Reftype = B.StockID 
		                    Where isNull( B.KittingYN , '' ) <> 'Y' And A.SubCode = 'STCK' and  A.VoucherNumber = '" & vDocumentNo & "' And IsNull(IsStock, 'Y')<>'N'
		                    Union ALL
		                    --Kitting Stock
		                    Select B.KittingID , ItemCode , CostCode , (B.DeductQty * A.Quantity ) , VoucherNumber  ,B.stockid Stk ,'KIT' stkType
		                    from m02SalesDet A 
		                    left Outer Join m14Kitting B on A.Reftype = B.StockID  
		                    Left Outer Join m14Stock C on A.Reftype = C.stockID 
		                    where isNull( C.KittingYN , '' )  = 'Y'  and A.SubCode = 'STCK' and  A.VoucherNumber = '" & vDocumentNo & "'  
	                    ) As SumQuantity Group By  Reftype , ItemCode , CostCode , VoucherNumber, stkType ,Stk
			                     ) as SalesDet
                    Left Outer Join m14StockOnHand B
                    on SalesDet.RefType = B.StockID and SalesDet.CostCode = B.Location and SalesDet.ItemCode  = B.StkLoca  
                    where (SalesDet.Quantity > B.ONHAND Or B.Code Is Null) And ( Select chkSalesinvNoQty From m14Location where Location =  B.location )=1 "
                    Using dsChecking = cls00Connection.getDataSet(SQL)
                        If RowCount(dsChecking) > 0 Then
                            pErrorCode = "NQ"

                            Dim update As String =
                                " Update A Set EC = 'NQ' From m02SalesDet A Inner Join ( " & SQL & " ) as B ON A.Reftype =
		                            CASE
			                            WHEN stktype = 'KIT' THEN B.stk
			                            ELSE B.Reftype
		                            END
                                  and A.VoucherNumber = B.VoucherNumber
                                  where A.VoucherNumber = '" & vDocumentNo & "' "
                            cls00Connection.UpdateData(update)
                            GoTo END_OF_CHECK
                        End If
                    End Using
                    'Using dsChecking = cls00Connection.getDataSet("Select 1 From m02SalesDet A  Where a.VoucherNUmber  = '" & vDocumentNo & "' And A.SubCode='STCK' 
                    '                                            And A.RefType not in (select StockID from m14StockOnhand ) ")
                    '    If RowCount(dsChecking) > 0 Then
                    '        Using dsC = cls00Connection.getDataSet("Select 1 From m02SalesDet A  Where a.VoucherNUmber  = '" & vDocumentNo & "' And A.SubCode='STCK' 
                    '                                                and ( Select chkSalesinvNoQty From m14Location where Location =  A.CostCode ) = 1")
                    '            If RowCount(dsC) > 0 Then
                    '                pErrorCode = "NQ"
                    '                Dim update As String =
                    '                    " Update A Set EC = 'NQ' From m02SalesDet A Inner Join ( " & SQL & " ) as B ON A.Reftype =
                    '                  CASE
                    '                   WHEN stktype = 'KIT' THEN B.stk
                    '                   ELSE B.Reftype
                    '                  END
                    '                      and A.VoucherNumber = B.VoucherNumber
                    '                      where A.VoucherNumber = '" & vDocumentNo & "' "
                    '                cls00Connection.UpdateData(update)
                    '                GoTo END_OF_CHECK
                    '            End If
                    '        End Using
                    '    End If
                    'End Using

                    Using dsStk = cls00Connection.getDataSet(" Select ( 'Stock ID : ' + A.Reftype + '   ' + A.CostCode + ' / ' +  A.ItemCode ) InvalidLocation
                                                   From m02SalesDet A Left Join m14Stock Stk on A.RefType=Stk.StockID
                                                    Left Join m14StockOnhand B 
                                                   on A.Reftype = B.stockID and A.CostCode = B.Location  and A.ItemCode  = B.StkLoca  
                                                   where a.VoucherNUmber  = '" & vDocumentNo & "' And Stk.KittingYN <> 'Y' 
                                                    And B.Location is Null And A.SubCode='STCK'")
                        If RowCount(dsStk) > 0 Then
                            pErrorCode = "NQ"


                            Dim update As String =
                                  " Update A Set EC = 'NQ'  From m02SalesDet A Left Join m14StockOnhand B 
                                                   on A.Reftype = B.stockID and A.CostCode = B.Location  and A.ItemCode  = B.StkLoca  
                                                   where a.VoucherNUmber  = '" & vDocumentNo & "' And B.Location is Null And A.SubCode='STCK'"
                            cls00Connection.UpdateData(update)
                            GoTo END_OF_CHECK
                        End If
                    End Using

                End If
            End If
END_OF_CHECK:

            If pErrorCode = "PASS" Then
                UpdateCheck = True
                ' Update UE
                pSql = "Update " & pHeader & " SET UE = '' WHERE VoucherNumber = '" & vDocumentNo & "' "

                If cls00Connection.UpdateData(pSql, vpConnStr) = False Then
                    Throw New Exception("<z02GL.UpdateCheck.END_OF_CHECK> Error Updating Record for UE field")
                End If
            Else
                UpdateCheck = False

                If pErrorCode <> "EOF" Then
                    ' Update UE
                    pSql = "UPDATE " & pHeader & " SET UE = '" & pErrorCode & "' WHERE VoucherNumber = '" & vDocumentNo & "' "
                    If cls00Connection.UpdateData(pSql, vpConnStr) = False Then
                        Throw New Exception("<z02GL.UpdateCheck.END_OF_CHECK> Error Updating Record for UE field")
                    End If

                    ' Pass Error Back
                    vErrorCode = pErrorCode
                End If
            End If

            pDsHeader.Clear()
            pDsHeader.Dispose()
            pDsDetail = Nothing
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function UpdateCheckDetUE(ByVal vDocumentNo As String, ByVal vModCode As String, Optional ByRef vErrorCode As String = "") As Boolean
        UpdateCheckDetUE = False
        Dim pHeader As String = ""
        Dim pDetail As String = ""
        Dim pSql As String = ""
        Dim pDsHeader As DataSet
        Dim pDsDetail As DataSet
        Dim TempDs As DataSet

        vErrorCode = ""
        Try
            Select Case vModCode
                Case "APIN"
                    pHeader = "m02payable"
                    pDetail = "m02payabledet"
                Case "ARIN"
                    pHeader = "m02sales"
                    pDetail = "m02salesdet"
                Case "PAYV"
                    pHeader = "m02payv"
                    pDetail = "m02payvdet"
                Case "RECV"
                    pHeader = "m02recv"
                    pDetail = "m02recvdet"
                Case "JRNV"
                    pHeader = "m02jrnv"
                    pDetail = "m02jrnvdet"
            End Select

            pDsHeader = cls00Connection.getDataSet("select * from " & pHeader & "  where VoucherNumber='" & vDocumentNo & "'")
            pDsDetail = cls00Connection.getDataSet("select * from " & pDetail & "  where VoucherNumber='" & vDocumentNo & "'")

            If RowCount(pDsHeader) <= 0 Then
                vErrorCode = " VOUCHERNUMBER MISSING "
                UpdateCheckDetUE = True
                Exit Function
            End If
            TempDs = New DataSet
            Select Case vModCode
                Case "JRNV"
                    cls00Connection.UpdateData("UPDATE  m02JRNVdet SET EC='' WHERE VoucherNumber='" & vDocumentNo & "'")
                    For I = 0 To RowCount(pDsDetail) - 1
                        TempDs.Clear()
                        Dim ECODE As String = ""
                        Select Case GetDsValue(pDsDetail, "SUB", I)
                            Case "DIST"
                                If LedgerCode_Exist(GetDsValue(pDsDetail, "LEDGERCODE", I), GetDsValue(pDsDetail, "SUBLEDGERCODE", I)) = False Then
                                    ECODE = "NL" : vErrorCode = " LEDGERCODE MISSING " : UpdateCheckDetUE = True
                                End If
                            Case "APIN"
                                TempDs = cls00Connection.getDataSet("select * from m02payable where vouchernumber='" & GetDsValue(pDsDetail, "reftype", I) & "'")
                                If RowCount(TempDs) <= 0 Then
                                    ECODE = "MP" : vErrorCode = " PAYABLE MISSING " : UpdateCheckDetUE = True
                                Else
                                    If GetDsValue(TempDs, "POSTSTATUS") = "V" Then
                                        ECODE = "PV" : vErrorCode = " PAYABLE VOIDED " : UpdateCheckDetUE = True
                                    End If
                                End If
                            Case "ARIN"
                                TempDs = cls00Connection.getDataSet("select * from m02SALES where vouchernumber='" & GetDsValue(pDsDetail, "reftype", I) & "'")
                                If RowCount(TempDs) <= 0 Then
                                    ECODE = "MS" : vErrorCode = " SALES INVOICE MISSING " : UpdateCheckDetUE = True
                                Else
                                    If GetDsValue(TempDs, "POSTSTATUS") = "V" Then
                                        ECODE = "SV" : vErrorCode = " SALES INVOICE VOIDED " : UpdateCheckDetUE = True
                                    End If
                                End If
                            Case "PROJ"
                                If GetDsValue(pDsDetail, "TrCode", I) = "MATR" Then
                                    TempDs = cls00Connection.getDataSet("select * from m12ProjectCostDet where PROJECTCODE='" & GetDsValue(pDsDetail, "reftype", I) & "' AND DETAILCODE='" & GetDsValue(pDsDetail, "COSTCODE", I) & "'")
                                    If RowCount(TempDs) <= 0 Then
                                        ECODE = "MC" : vErrorCode = " COST DETAIL MISSING " : UpdateCheckDetUE = True
                                    End If
                                    TempDs.Clear()
                                    TempDs = cls00Connection.getDataSet("select * from m12MaterialCatalog where stockid='" & GetDsValue(pDsDetail, "ITEMCODE", I) & "' ")
                                    If RowCount(TempDs) <= 0 Then
                                        ECODE = "IM" : vErrorCode = " INVALID MATERIAL " : UpdateCheckDetUE = True
                                    End If
                                End If
                        End Select
                        cls00Connection.UpdateData("UPDATE  m02JRNVdet SET EC='" & ECODE & "' WHERE CODE='" & GetDsValue(pDsDetail, "CODE", I) & "'")
                        cls00Connection.UpdateData("UPDATE  m02JRNV SET EC='" & ECODE & "' WHERE CODE='" & GetDsValue(pDsHeader, "CODE") & "'")
                    Next I

                Case "RECV", "PAYV", "ARIN", "APIN" 'no finish

            End Select
            TempDs.Clear()
            TempDs.Dispose()

            pDsHeader.Clear()
            pDsHeader.Dispose()
            pDsDetail = Nothing
        Catch ex As Exception
            MsgBox("<z02GL.UpdateCheck> " & ex.Message)
        End Try
    End Function

    Public Function UpdateHeader(ByVal pDocumentNo As String, ByVal pModCode As String,
      Optional ByVal pCompanyNo As String = "", Optional ByVal pLedgerCode As String = "",
      Optional ByVal pSubLedger As String = "", Optional ByVal pSrcDsDetail As DataSet = Nothing) As Boolean
        UpdateHeader = False

        Dim strHeaderTable As String = "", strDetailTable As String = "", strSql As String = ""
        Dim dsHeader As DataSet = New DataSet, dsDetail As DataSet = New DataSet, dsCOA As DataSet = New DataSet
        Dim strSqlConn As String = ""

        Try
            ' Retrive for the Connection Info by CompanyNo for Multi-Company auto-posting purpose
            If pCompanyNo <> "" Then
                cls00Connection.setConnStr(vpSqlServer, pCompanyNo)
                strSqlConn = vpConnStrComp
                If strSqlConn = "" Then Exit Function
            End If

            ' Use the current connection info
            If strSqlConn = "" Then strSqlConn = vpConnStr

            ''''''''''''''''''''''''''''''''''''''''''''''''''''''
            ' Pick DataBase to Update
            Select Case pModCode
                Case "APIN"
                    strHeaderTable = "m02Payable"
                    strDetailTable = "m02PayableDet"
                Case "ARIN"
                    strHeaderTable = "m02Sales"
                    strDetailTable = "m02SalesDet"
                Case "PAYV"
                    strHeaderTable = "m02Payv"
                    strDetailTable = "m02PayvDet"
                Case "RECV"
                    strHeaderTable = "m02Recv"
                    strDetailTable = "m02RecvDet"
                Case "JRNV"
                    strHeaderTable = "m02Jrnv"
                    strDetailTable = "m02JrnvDet"
            End Select
            'Dim ds = cls00Connection.getDataSet("select * from " & strHeaderTable & " where VoucherNumber = '" & pDocumentNo & "'")
            'If GetDsValue(ds, "PostStatus") = "P" Then Exit Function 'do not recalculate if status is P
            ''''''''''''''''''''''''''''''''''''''''''''''''''''''''
            ' Retrieve LedgerName from m02ChartOfAccounts table 
            strSql = " SELECT * FROM m02ChartOfAccounts WHERE LedgerCode = '" & pLedgerCode & "' "
            dsCOA = cls00Connection.getDataSet(strSql, vpConnStr)

            ''''''''''''''''''''''''''''''''''''''''''''''''''''''''
            ' Update Detail table
            Select Case pModCode
                Case "APIN", "ARIN", "PAYV", "RECV"
                    strSql = "UPDATE " & strDetailTable & " SET AppliedBase = IsNull(ValueBase, 0) + IsNull(GstBase, 0), " &
                            "AppliedOriginal = IsNull(ValueOriginal, 0) + IsNull(GstOriginal, 0) WHERE VoucherNumber = '" & pDocumentNo & "'"

                    If cls07Parameter.Parameter_Retrieve("IAF-ACTIVATE") = "Y" Then
                        strSql = "UPDATE " & strDetailTable & " SET AppliedBase = IsNull(subValueBase, 0) + IsNull(subGstBase, 0), " &
                           "AppliedOriginal = IsNull(subValueOriginal, 0) + IsNull(subGstOriginal, 0) WHERE VoucherNumber = '" & pDocumentNo & "'"
                    End If

                Case "JRNV"
                    ' No need to calculate for detail
                    GoTo SKIP_DETAIL
            End Select

            dsDetail = cls00Connection.getDataSet(strSql, vpConnStr)

SKIP_DETAIL:
            '''''''''''''''''''''''''''''''''''''''''''''''''''''''
            ' Sum up amount from detail
            Select Case pModCode
                Case "APIN", "ARIN"
                    strSql = "SELECT SUM(IsNull(ValueBase, 0)) AS sValueBase, SUM(IsNull(GstBase, 0)) AS sGstBase, SUM(IsNull(AppliedBase, 0)) AS sAppliedBase, " &
                          "SUM(IsNull(ValueOriginal, 0)) AS sValueOriginal, SUM(IsNull(GstOriginal, 0)) AS sGstOriginal, SUM(IsNull(AppliedOriginal, 0)) AS sAppliedOriginal " &
                          "FROM " & strDetailTable & " WHERE VoucherNumber = '" & pDocumentNo & "' "
                Case "PAYV", "RECV"
                    strSql = "SELECT SUM(AppliedBase) AS sAppliedBase, " &
                          "SUM(AppliedOriginal) AS sAppliedOriginal " &
                          "FROM " & strDetailTable & " WHERE VoucherNumber = '" & pDocumentNo & "' "
                Case "JRNV"
                    ' Check the balance of the amt from source for a particular
                    ' PROJ then calculate the difference of the amt 
                    If pCompanyNo <> "" Then
                        strSql = "SELECT SUM(IsNull(DebitBase, 0)) AS sDebitBase, SUM(IsNull(CreditBase, 0)) AS sCreditBase " &
                                 "FROM " & strDetailTable & " WHERE RefType = '" & pSrcDsDetail.Tables(0).Rows(0)!RefType.ToString & "' " &
                                 "AND VoucherNumber = '" & pSrcDsDetail.Tables(0).Rows(0)!VoucherNumber.ToString & "' "
                    Else
                        strSql = "SELECT SUM(IsNull(DebitBase, 0)) AS sDebitBase, " &
                                 "SUM(IsNull(CreditBase, 0)) AS sCreditBase " &
                                 "FROM " & strDetailTable & " WHERE VoucherNumber = '" & pDocumentNo & "' "
                    End If
            End Select

            If pModCode = "JRNV" And pCompanyNo <> "" Then
                dsDetail = cls00Connection.getDataSet(strSql, vpConnStr)
            Else
                dsDetail = cls00Connection.getDataSet(strSql, strSqlConn)
            End If

            With dsDetail
                Select Case pModCode
                    Case "APIN", "ARIN"
                        ' Generate SQL For Header
                        If dsDetail.Tables(0).Rows.Count <= 0 Then
                            strSql = "UPDATE " & strHeaderTable & " SET ValueBase = 0, GstBase = 0, AppliedBase = 0, " &
                                     "ValueOriginal = 0, GstOriginal = 0, AppliedOriginal = 0 " &
                                     "WHERE VoucherNumber = '" & pDocumentNo & "'"
                        Else
                            strSql = "UPDATE " & strHeaderTable & " SET ValueBase = " & Val(.Tables(0).Rows(0)!sValueBase.ToString) & ", GstBase = " & Val(.Tables(0).Rows(0)!sGstBase.ToString) & ", AppliedBase = " & Val(.Tables(0).Rows(0)!sAppliedBase.ToString) & ", " &
                                     "ValueOriginal = " & Val(.Tables(0).Rows(0)!sValueOriginal.ToString) & ", GstOriginal = " & Val(.Tables(0).Rows(0)!sGstOriginal.ToString) & ", AppliedOriginal = " & Val(.Tables(0).Rows(0)!sAppliedOriginal.ToString) & " " &
                                     "WHERE VoucherNumber = '" & pDocumentNo & "'"
                        End If
                    Case "PAYV", "RECV"
                        ' Generate SQL For Header
                        If dsDetail.Tables(0).Rows.Count <= 0 Then
                            strSql = "UPDATE " & strHeaderTable & " SET AppliedBase = 0, " &
                                     "AppliedOriginal = 0 " &
                                     "WHERE VoucherNumber = '" & pDocumentNo & "'"
                        Else
                            strSql = "UPDATE " & strHeaderTable & " SET AppliedBase = " & Val(.Tables(0).Rows(0)!sAppliedBase.ToString) & ", " &
                                     "AppliedOriginal = " & Val(.Tables(0).Rows(0)!sAppliedOriginal.ToString) &
                                     " WHERE VoucherNumber = '" & pDocumentNo & "'"
                        End If
                    Case "JRNV"
                        ' Generate SQL For Header
                        If dsDetail.Tables(0).Rows.Count <= 0 Then
                            strSql = "UPDATE " & strHeaderTable & " SET DebitBase = 0, " &
                                     "CreditBase = 0, DifferenceBase = 0 " &
                                     "WHERE VoucherNumber = '" & pDocumentNo & "'"
                        Else
                            If pCompanyNo <> "" Then
                                With pSrcDsDetail
                                    If Val(.Tables(0).Rows(0)!DebitBase.ToString) > Val(.Tables(0).Rows(0)!CreditBase.ToString) Then
                                        Call cls02Jrnv.Jrnv_Detail_Insert(.Tables(0).Rows(0)!VoucherNumberTo.ToString, "DIST", .Tables(0).Rows(0)!MainRef.ToString,
                                            .Tables(0).Rows(0)!RefType.ToString, .Tables(0).Rows(0)!Description.ToString, .Tables(0).Rows(0)!Currency.ToString, Val(.Tables(0).Rows(0)!ExchangeRate.ToString),
                                            0, 0, Val(.Tables(0).Rows(0)!DebitBase.ToString), Val(.Tables(0).Rows(0)!DebitBase.ToString), pLedgerCode & "",
                                            dsCOA.Tables(0).Rows(0)!Ledgername.ToString, .Tables(0).Rows(0)!SubType.ToString.ToString, .Tables(0).Rows(0)!TrCode.ToString, .Tables(0).Rows(0)!SubCat.ToString,
                                            .Tables(0).Rows(0)!ExchangePL.ToString, pSubLedger, "", "", .Tables(0).Rows(0)!Quantity.ToString, .Tables(0).Rows(0)!UnitMs.ToString,
                                           .Tables(0).Rows(0)!ContactType.ToString, .Tables(0).Rows(0)!CustCode.ToString, .Tables(0).Rows(0)!CustName.ToString, .Tables(0).Rows(0)!Department.ToString,
                                            .Tables(0).Rows(0)!JobOrder.ToString, .Tables(0).Rows(0)!ProspectID.ToString, .Tables(0).Rows(0)!SubContractID.ToString, .Tables(0).Rows(0)!ClaimReten.ToString,
                                            vpCompanyNo, "JRNV", .Tables(0).Rows(0)!VoucherNumber.ToString, pCompanyNo)
                                    ElseIf Val(.Tables(0).Rows(0)!CreditBase.ToString) > Val(.Tables(0).Rows(0)!DebitBase.ToString) Then
                                        Call cls02Jrnv.Jrnv_Detail_Insert(.Tables(0).Rows(0)!VoucherNumberTo.ToString, "DIST", .Tables(0).Rows(0)!MainRef.ToString,
                                            .Tables(0).Rows(0)!RefType.ToString, .Tables(0).Rows(0)!Description.ToString, .Tables(0).Rows(0)!Currency.ToString, Val(.Tables(0).Rows(0)!ExchangeRate.ToString),
                                            Val(.Tables(0).Rows(0)!CreditBase.ToString), Val(.Tables(0).Rows(0)!CreditBase.ToString), 0, 0, pLedgerCode & "",
                                            dsCOA.Tables(0).Rows(0)!Ledgername.ToString, .Tables(0).Rows(0)!SubType.ToString, .Tables(0).Rows(0)!TrCode.ToString, .Tables(0).Rows(0)!SubCat.ToString,
                                             .Tables(0).Rows(0)!ExchangePL.ToString, pSubLedger, "", "", .Tables(0).Rows(0)!Quantity.ToString, .Tables(0).Rows(0)!UnitMs.ToString,
                                             .Tables(0).Rows(0)!ContactType.ToString, .Tables(0).Rows(0)!CustCode.ToString, .Tables(0).Rows(0)!CustName.ToString, .Tables(0).Rows(0)!Department.ToString,
                                             .Tables(0).Rows(0)!JobOrder.ToString, .Tables(0).Rows(0)!ProspectID.ToString, .Tables(0).Rows(0)!SubContractID.ToString, .Tables(0).Rows(0)!ClaimReten.ToString,
                                            vpCompanyNo, "JRNV", .Tables(0).Rows(0)!VoucherNumber.ToString, pCompanyNo)
                                    End If
                                End With
                                ' Update Header of Jrnv for targeted company
                                strSql = "UPDATE " & strHeaderTable & " SET DebitBase = " _
                                     & "(SELECT SUM(DebitBase) FROM " & strDetailTable _
                                     & " WHERE VoucherNumber = '" & pDocumentNo & "'), " _
                                     & "CreditBase = (SELECT SUM(CreditBase) FROM " & strDetailTable _
                                     & " WHERE VoucherNumber = '" & pDocumentNo & "'), DifferenceBase = " _
                                     & "(SELECT SUM(DebitBase) FROM " & strDetailTable & " WHERE VoucherNumber = '" _
                                     & pDocumentNo & "') - (SELECT SUM(CreditBase) FROM " & strDetailTable _
                                     & " WHERE VoucherNumber = '" & pDocumentNo & "') " _
                                     & "WHERE VoucherNUmber = '" & pDocumentNo & "' "
                            Else
                                strSql = "UPDATE " & strHeaderTable & " SET DebitBase = " & Val(.Tables(0).Rows(0)!sDebitBase.ToString) & ", " &
                                    "CreditBase = " & Val(.Tables(0).Rows(0)!sCreditBase.ToString) & ", DifferenceBase = " &
                                    (Val(.Tables(0).Rows(0)!sDebitBase.ToString) - Val(.Tables(0).Rows(0)!sCreditBase.ToString)) &
                                    "WHERE VoucherNumber = '" & pDocumentNo & "'"
                            End If
                        End If
                End Select
            End With

            '''''''''''''''''''''''''''''''''''''''''''''''''
            ' Update Header
            dsHeader = cls00Connection.getDataSet(strSql, vpConnStr)

            '''''''''''''''''''''''''''''''''''''''''''''''''
            ' Update Header's BalanceOriginal and BalanceBase
            Select Case pModCode
                Case "APIN"
                    strSql = "UPDATE " & strHeaderTable & " SET " &
                    "BalanceOriginal = ValueOriginal + GSTOriginal - PaymentOriginal - DebitOriginal," &
                    "BalanceBase = ValueBase + GSTBase - PaymentBase - DebitBase " &
                    "where VoucherNumber = '" & pDocumentNo & "' "

                Case "ARIN"
                    strSql = "UPDATE " & strHeaderTable & " SET " &
                    "BalanceOriginal = ValueOriginal + GSTOriginal - ReceiptOriginal - CreditOriginal," &
                    "BalanceBase = ValueBase + GSTBase - ReceiptBase  - CreditBase " &
                    "where VoucherNumber = '" & pDocumentNo & "' "

                Case "PAYV"
                    If pCompanyNo <> "" Then
                        strSql = "UPDATE " & strHeaderTable & " SET ChequeAmount = AppliedOriginal, BankAmount = AppliedOriginal, " &
                               "BaseAmount = AppliedOriginal * ExchangeRate " &
                               "WHERE VoucherNumber = '" & pDocumentNo & "' "
                    Else
                        GoTo CLOSE_RECORDSET
                    End If

                Case "JRNV"
                    If pCompanyNo <> "" Then
                        strSql = "SELECT DifferenceBase, DebitBase, CreditBase FROM " & strHeaderTable _
                             & " WHERE VoucherNumber = '" & pDocumentNo & "' "

                        dsDetail = cls00Connection.getDataSet(strSql, vpConnStr)
                        With dsDetail
                            If Val(.Tables(0).Rows(0)!DifferenceBase.ToString) <> 0 Then
                                ' [NOTE] Purpose of doing this is Jrnv must have Dr & Cr amt balance
                                If .Tables(0).Rows(0)!DebitBase.ToString > .Tables(0).Rows(0)!CreditBase.ToString Then
                                    ' Make Credit amount same with Debit amount
                                    strSql = "UPDATE " & strHeaderTable & " SET CreditBase = " & Val(.Tables(0).Rows(0)!DebitBase.ToString) _
                                         & " WHERE VoucherNumber = '" & pDocumentNo & "' "
                                ElseIf Val(.Tables(0).Rows(0)!CreditBase.ToString) > Val(.Tables(0).Rows(0)!DebitBase.ToString) Then
                                    ' Make Debit amount same with Credit amount
                                    strSql = "UPDATE " & strHeaderTable & " SET DebitBase = " & Val(.Tables(0).Rows(0)!CreditBase.ToString) _
                                         & " WHERE VoucherNumber = '" & pDocumentNo & "' "
                                End If
                            Else
                                GoTo CLOSE_RECORDSET
                            End If
                        End With
                    Else
                        GoTo CLOSE_RECORDSET
                    End If

            End Select

            If pModCode = "APIN" Or pModCode = "ARIN" Or pModCode = "PAYV" Or pModCode = "JRNV" Then
                dsHeader = cls00Connection.getDataSet(strSql, vpConnStr)
            End If

            If (pModCode = "ARIN" Or pModCode = "APIN") And vpMod0275 And (vppTaxCurrency <> "") And (vppTaxCountry.ToUpper = "SINGAPORE_F.TAX") Then
                strSql = "UPDATE " & strHeaderTable & " SET GSTFx = isNull(TaxExRate , 0) * isNull(GstOriginal , 0)  " &
                               "WHERE VoucherNumber = '" & pDocumentNo & "' "
                dsDetail = cls00Connection.getDataSet(strSql, vpConnStr)
            End If

        Catch ex As Exception
            Throw ex
        Finally
            dsHeader.Clear()
            dsHeader.Dispose()

            dsDetail.Clear()
            dsDetail.Dispose()
        End Try

CLOSE_RECORDSET:
        dsHeader.Clear()
        dsHeader.Dispose()

        dsDetail.Clear()
        dsDetail.Dispose()
    End Function

    Private Function UpdateCheck_Recv_HP(ByVal pVoucherNumber As String) As Boolean
        Try
            UpdateCheck_Recv_HP = True
            Dim vRsTemp As New DataSet, vSql As String

            '1, The Receipt doesn't have HP related data, TRUE
            vSql = "SELECT VoucherNumber FROM m02RecvDet WHERE VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' " &
                "   AND (SubCode = 'HPHI' OR SubCode = 'HPHS') "
            vRsTemp = cls00Connection.getDataSet(vSql)
            If RowCount(vRsTemp) <= 0 Then
                vRsTemp.Clear() : vRsTemp.Dispose()
                Exit Function
            End If

            '2, The Checking for all the 4 ledgercodes from parameters
            Dim LSledger(4) As String, i As Integer

            LSledger(1) = vppLedgerZhpHpprin
            LSledger(2) = vppLedgerZhpHpint
            LSledger(3) = vppLedgerZhpHplte
            LSledger(4) = vppLedgerZhpHpsett

            For i = 1 To 4
                If LSledger(i) <> "" Then
                    vSql = "SELECT A.* FROM m02ChartofAccounts A, m02RecvDet B WHERE A.SubLedgerCode = B.SubLedgerCode " &
                        " AND (B.SubCode = 'HPHI' OR B.SubCode = 'HPHS') AND A.LedgerCode = '" & LSledger(i) & "' " &
                        " AND  VoucherNumber = '" & cls00Regional.String_Filter(pVoucherNumber) & "' "

                    vRsTemp = cls00Connection.getDataSet(vSql)
                    If RowCount(vRsTemp) <= 0 Then      'The Ledger + SubLedger not exist in Chart of Account, FALSE
                        UpdateCheck_Recv_HP = False
                        vRsTemp.Clear()
                        Exit Function
                    End If
                End If
            Next i
            vRsTemp.Clear() : vRsTemp.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function UpdateCheckError(ByVal pErrorCode As String) As String
        Try
            UpdateCheckError = ""

            Select Case pErrorCode
                Case "DO"
                    UpdateCheckError = "Wrong Status"
                Case "ND"
                    UpdateCheckError = "No Detail"
                Case "VR"
                    UpdateCheckError = "Empty Vehicle Stock ID"
                Case "HL"
                    UpdateCheckError = "Header Ledger Not Exist"
                Case "DL"
                    UpdateCheckError = "Detail Ledger Not Exist"
                Case "AY"
                    UpdateCheckError = "Not Current Accounting Year"
                Case "CR"
                    UpdateCheckError = "Currency Error"
                Case "TB"
                    UpdateCheckError = "Detail Debit Amount & Credit Amount Not Balance Error"
                Case "NQ"
                    UpdateCheckError = "Negative Quantity"
                Case "NG"
                    UpdateCheckError = "Invalid Group ID"
                Case "ND"
                    UpdateCheckError = "Invalid Detail ID"
            End Select
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ' Checking on GL related errors before posting to GL Accounts
    Public Function GLCheck(ByVal vDocumentNo As String, ByVal vModCode As String, Optional ByRef vErrorCode As String = "") As Boolean
        GLCheck = False

        Dim pHeader As String = ""
        Dim pDetail As String = ""
        Dim pErrorCode As String
        Dim pSql As String
        Dim pDsHeader As DataSet
        Dim pDsDetail As DataSet

        pErrorCode = "PASS"

        Select Case vModCode
            Case "APIN"
                pHeader = "m02payable"
                pDetail = "m02payabledet"
            Case "ARIN"
                pHeader = "m02sales"
                pDetail = "m02salesdet"
            Case "PAYV"
                pHeader = "m02payv"
                pDetail = "m02payvdet"
            Case "RECV"
                pHeader = "m02recv"
                pDetail = "m02recvdet"
            Case "JRNV"
                pHeader = "m02jrnv"
                pDetail = "m02jrnvdet"
        End Select

        pSql = "SELECT * FROM " & pHeader & " WHERE VoucherNumber = '" & vDocumentNo & "' "
        pDsHeader = cls00Connection.getDataSet(pSql, vpConnStr)

        If pDsHeader.Tables(0).Rows.Count <= 0 Then
            pErrorCode = "EOF"
            GoTo END_OF_CHECK
        Else
            ' Check if the document status is POSTED
            If UCase(pDsHeader.Tables(0).Rows(0)!PostStatus.ToString) <> "P" Then
                pErrorCode = "DO"
                GoTo END_OF_CHECK
            End If

            ' Check if the Header's Accounting Year =  SYstem parameter Current year
            If Left(pDsHeader.Tables(0).Rows(0)!GlPeriod, 4) <> vppPeriodCurYear Then
                pErrorCode = "AY"
                GoTo END_OF_CHECK
            End If
        End If

        ' Delete detail where SUB or Ledger Code is empty
        pSql = "DELETE FROM " & pDetail & " WHERE VoucherNumber = '" & vDocumentNo & "' AND (LedgerCode IS NULL OR LedgerCode = '') "

        Select Case vModCode
            Case "JRNV"
                pSql = pSql & "AND (Sub IS NULL OR Sub = '') "
            Case Else
                pSql = pSql & "AND (SubCode IS NULL OR SubCode = '') "
        End Select

        If cls00Connection.UpdateData(pSql, vpConnStr) = False Then MsgBox("error in check go GL")

        ' Check if the document has detail
        pSql = "SELECT * FROM " & pDetail & " WHERE VoucherNumber = '" & vDocumentNo & "' "

        pDsDetail = cls00Connection.getDataSet(pSql, vpConnStr)

        If pDsDetail.Tables(0).Rows.Count <= 0 Then
            pErrorCode = "ND"
            GoTo END_OF_CHECK
        End If

        ' Make the data equal
        Call UpdateHeader(vDocumentNo, vModCode)

        If vModCode = "JRNV" Then GoTo LedgerCode_Detail

        ' Check if the Detail's LedgerCode+SubLedger in ChartOfAccounts using LEFT OUTER JOIN
        ' Check null for voucher's sub ledger, payv or recv may have null sub ledgers
        Select Case vModCode
            Case "APIN", "ARIN"
                ' m02Voucher <- m02ChartofAccounts
                pSql = "SELECT B.LedgerCode FROM " & pHeader & " A LEFT OUTER JOIN m02ChartOfAccounts B ON A.LedgerCode = B.LedgerCode " _
                     & "AND ISNULL(A.SubLedgerCode,'') = B.SubLedgerCode " _
                     & "WHERE A.VoucherNumber = '" & vDocumentNo & "' AND B.LedgerCode IS NULL "
            Case "PAYV", "RECV"
                '(m02Voucher - m02Bank) <- m02ChartofAccounts
                pSql = "SELECT C.LedgerCode FROM (" & pHeader & " A INNER JOIN m02Bank B ON A.BankID = B.BankID) LEFT OUTER JOIN m02ChartofAccounts C " &
                        "ON B.LedgerCode = C.LedgerCode AND ISNULL(B.SubLedgerCode,'') = C.SubLedgerCode " &
                        "WHERE A.VoucherNumber = '" & vDocumentNo & "' AND C.LedgerCode IS NULL "
        End Select

        pDsHeader = cls00Connection.getDataSet(pSql, vpConnStr)

        If pDsHeader.Tables(0).Rows.Count > 0 Then
            pErrorCode = "HL"
            GoTo END_OF_CHECK
        End If

        If vModCode = "RECV" Then ' DETAIL DEBIT AMOUNT & CREDIT AMOUNT NOT BALANCE FOR GOGL
            If RowCount(pDsDetail) > 0 Then
                For L = 0 To RowCount(pDsDetail) - 1
                    Select Case UCase(GetDsValue(pDsDetail, "SUBCODE", L))
                        Case "HPHI", "HPHS"
                            If CDec(Val(GetDsValue(pDsDetail, "AppliedBase", L))) - (CDec(Val(GetDsValue(pDsDetail, "r78_ppd", L))) + CDec(Val(GetDsValue(pDsDetail, "r78_ipd", L))) + CDec(Val(GetDsValue(pDsDetail, "Lte_Pd", L))) + CDec(Val(GetDsValue(pDsDetail, "Othr_Chg", L))) + (CDec(Val(GetDsValue(pDsDetail, "AppliedBase", L))) - CDec(Val(GetDsValue(pDsDetail, "r78_ppd", L))) - CDec(Val(GetDsValue(pDsDetail, "r78_ipd", L))) - CDec(Val(GetDsValue(pDsDetail, "Lte_Pd", L))) - CDec(Val(GetDsValue(pDsDetail, "Othr_Chg", L))))) <> 0 Then
                                pErrorCode = "TB"
                                GoTo END_OF_CHECK
                            End If
                    End Select
                Next
            End If
        End If



LedgerCode_Detail:
        ' Check if the Detail's LedgerCode+SubLedger in ChartOfAccounts using LEFT OUTER JOIN
        ' Check null for voucher's sub ledger, payv or recv may have null sub ledgers
        Select Case vModCode
            Case "JRNV"
                pSql = "SELECT B.LedgerCode FROM " & pDetail & " A LEFT OUTER JOIN m02ChartOfAccounts B ON " _
                & "A.LedgerCode = B.LedgerCode AND ISNULL(A.SubLedgerCode,'') = B.SubLedgerCode " _
                & "WHERE A.VoucherNumber = '" & vDocumentNo & "' AND B.LedgerCode IS NULL "
            Case Else
                pSql = "SELECT B.LedgerCode FROM " & pDetail & " A LEFT OUTER JOIN m02ChartOfAccounts B ON " _
                & "A.LedgerCode = B.LedgerCode AND ISNULL(A.SubLedgerCode, '') = B.SubLedgerCode " _
                & "WHERE A.VoucherNumber = '" & vDocumentNo & "' AND (B.LedgerCode IS NULL " _
                & "AND A.SubCode <> 'LINE') "
        End Select

        Dim DsDetailChecking = cls00Connection.getDataSet(pSql, vpConnStr)
        If DsDetailChecking.Tables(0).Rows.Count > 0 Then
            pErrorCode = "DL"
            GoTo END_OF_CHECK
        End If

        Using dsGroupExist = cls00Connection.getDataSet("Select * from " & pDetail & " Where VoucherNumber = '" & vDocumentNo & "' And isnull(GroupID,'')<>'' ")
            If RowCount(dsGroupExist) > 0 Then
                For i = 0 To RowCount(dsGroupExist) - 1
                    Dim hTable As New Hashtable()
                    hTable.Add("@LedgerCode", GetDsValue(dsGroupExist, "LedgerCode", i))
                    hTable.Add("@SubLedgerCode", GetDsValue(dsGroupExist, "SubLedgerCode", i))
                    hTable.Add("@GroupID", GetDsValue(dsGroupExist, "GroupID", i))
                    pSql = "select * From m02COAGroup where LedgerCode=@LedgerCode and SubLedgerCode=@SubLedgerCode and GroupID=@GroupID"
                    Using dsGroup = cls00Connection.getDataSet(pSql, hTable)
                        If dsGroup.Tables(0).Rows.Count <= 0 Then
                            pErrorCode = "NG"
                            GoTo END_OF_CHECK
                        End If
                    End Using

                    If GetDsValue(dsGroupExist, "DetailID", i) <> "" Then
                        hTable.Add("@DetailID", GetDsValue(dsGroupExist, "DetailID", i))
                        pSql = "select * From m02COAGroupDet where LedgerCode=@LedgerCode and SubLedgerCode=@SubLedgerCode and GroupID=@GroupID and DetailID=@DetailID"
                        Using dsGroup = cls00Connection.getDataSet(pSql, hTable)
                            If dsGroup.Tables(0).Rows.Count <= 0 Then
                                pErrorCode = "ND"
                                GoTo END_OF_CHECK
                            End If
                        End Using
                    End If
                Next
            End If
        End Using
END_OF_CHECK:
        If pErrorCode = "PASS" Then
            GLCheck = True
            ' Update UE
            pSql = "UPDATE " & pHeader & " SET GE = '' WHERE VoucherNumber = '" & vDocumentNo & "' "
            If cls00Connection.UpdateData(pSql, vpConnStr) = False Then MsgBox("check go GL error")
        Else
            GLCheck = False
            If pErrorCode <> "EOF" Then
                ' Update UE
                pSql = "UPDATE " & pHeader & " SET GE = '" & pErrorCode & "' WHERE VoucherNumber = '" & vDocumentNo & "' "

                If cls00Connection.UpdateData(pSql, vpConnStr) = False Then MsgBox("Check go GL error")
                vErrorCode = pErrorCode
            End If
        End If
    End Function

    Public Function GlTrans_Common(ByVal vDocumentNo As String, ByVal vModCode As String, ByVal tType As String) As Boolean
        Try
            GlTrans_Common = GlTrans_Common(vDocumentNo, vModCode, tType, True)
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ' Common Routine for GL Transaction
    Public Function GlTrans_Common(ByVal vDocumentNo As String, ByVal vModCode As String, ByVal tType As String, ByVal pPrompt As Boolean) As Boolean
        GlTrans_Common = False

        Dim pHeader As String = ""
        Dim pDetail As String = ""
        Dim pSql As String
        Dim pLedgerCode As String = ""
        Dim pSubLedgerCode As String = ""

        Dim pDsHeader As DataSet
        Dim pDsDetail As DataSet

        Dim HeaderBase As Double
        Dim HeaderOriginal As Double
        Dim DetailBase As Double, DetailOriginal As Double
        Dim Detail_r78_ppd As Double, Detail_r78_ipd As Double, Detail_lte_pd As Double, Detail_Late_Serv_Chrg As Double, Detail_Add_Chrg As Double ' Variables for HP instal/Settle, the sign may change
        Dim InterestAmt As Double = 0
        Dim Rebate As Double = 0
        Dim GSTBase As Double
        Dim GSTOriginal As Double
        Dim GSTBaseDisallowed As Double
        Dim GSTOriginalDisallowed As Double
        Dim ContactType As String = ""
        Dim CustCode As String = ""
        Dim vCode As Integer = 0
        Dim vCodeDet As Integer = 0

        Dim vTYPE As String = ""
        Dim pSubCode As String = ""
        Dim pWipType As String, pSubCat As String
        Dim ProjDetailBase As Double

        Dim vGlDesc As String


        ' Get the table name
        Select Case vModCode
            Case "APIN"
                pHeader = "m02payable"
                pDetail = "m02payabledet"
            Case "ARIN"
                pHeader = "m02sales"
                pDetail = "m02salesdet"
            Case "PAYV"
                pHeader = "m02payv"
                pDetail = "m02payvdet"
            Case "RECV"
                pHeader = "m02recv"
                pDetail = "m02recvdet"
            Case "JRNV"
                pHeader = "m02jrnv"
                pDetail = "m02jrnvdet"
        End Select
        If pDetail <> "m02jrnvdet" Then
            Dim sqlUpdateDpToDm = "update " & pDetail & " Set GST='DM' where GST='DP'"
            cls00Connection.UpdateData(sqlUpdateDpToDm)
        End If
        '''''''''''''''''''''''''''''''''''''''''''''
        ' For Header (Retrieve data)
        pSql = "SELECT * FROM " & pHeader & " WHERE VoucherNumber = '" & vDocumentNo & "'"
        pDsHeader = cls00Connection.getDataSet(pSql, vpConnStr)

        If RowCount(pDsHeader) <= 0 Then Exit Function
        Dim vTransactionID As Decimal = 0

        If cls07Parameter.Parameter_Retrieve("IAF-ACTIVATE") <> "Y" Then
            vTransactionID = cls02Accounts.Account_getTransactionID()
            If Val(vTransactionID) = 0 Then
                If pPrompt Then
                    MsgBox("Error Transaction ID !")
                End If
                Exit Function
            End If
        End If

        If cls07Parameter.Parameter_Retrieve("IAF-ACTIVATE") = "Y" And (vModCode = "APIN" Or vModCode = "ARIN") Then
            Dim pSql1 As String = "select * from " & pDetail & " where VoucherNumber = '" & vDocumentNo & "'"
            Dim checkDs As DataSet = cls00Connection.getDataSet(pSql1, vpConnStr)
            Dim checkAppliedBase As Decimal = 0
            For i = 0 To RowCount(checkDs) - 1
                checkAppliedBase = checkAppliedBase + GetDsValue(checkDs, "AppliedBase", i)
            Next
            checkDs.Clear()
            checkDs.Dispose()
            If checkAppliedBase <> Format2Value(GetDsValue(pDsHeader, "AppliedBase")) Then
                Exit Function
            End If
        End If


        With pDsHeader
            Select Case vModCode
                Case "APIN", "ARIN"
                    HeaderBase = Val(.Tables(0).Rows(0)!ValueBase.ToString) + Val(.Tables(0).Rows(0)!GSTBase.ToString)
                    HeaderOriginal = Val(.Tables(0).Rows(0)!ValueOriginal.ToString) + Val(.Tables(0).Rows(0)!GSTOriginal.ToString)
                    ContactType = .Tables(0).Rows(0)!ContactType.ToString
                    CustCode = .Tables(0).Rows(0)!CustCode.ToString

                Case "PAYV", "RECV"
                    HeaderBase = Val(.Tables(0).Rows(0)!BaseAmount.ToString)
                    HeaderOriginal = Val(.Tables(0).Rows(0)!ChequeAmount.ToString)
                    ContactType = .Tables(0).Rows(0)!ContactTypeAcc.ToString
                    CustCode = .Tables(0).Rows(0)!CustomerCodeAcc.ToString

                Case "JRNV"
                    ContactType = ""
                    CustCode = ""

                    GoTo DETAIL
            End Select

            ' For Header (Add Transaction)
            ' Get the LedgerCode for Header (from Bank if Payment or Receipt)
            Select Case vModCode
                Case "APIN", "ARIN"
                    pLedgerCode = .Tables(0).Rows(0)!ledgercode.ToString
                    pSubLedgerCode = .Tables(0).Rows(0)!SubLedgerCode.ToString
                Case "PAYV", "RECV"
                    Dim pDsBank As DataSet
                    pSql = "Select LedgerCode,SubLedgerCode from m02Bank where BankID = '" & .Tables(0).Rows(0)!BankID.ToString & "'"
                    pDsBank = cls00Connection.getDataSet(pSql, vpConnStr)
                    pLedgerCode = pDsBank.Tables(0).Rows(0)!ledgercode.ToString
                    pSubLedgerCode = pDsBank.Tables(0).Rows(0)!SubLedgerCode.ToString
            End Select

            vCode = Val(.Tables(0).Rows(0)!Code.ToString)
            vGlDesc = Get_GoGLDesc(vModCode, vModCode, vDocumentNo)
            If cls07Parameter.Parameter_Retrieve("IAF-ACTIVATE") <> "Y" Then
                Select Case vModCode
                    Case "APIN"
                        If vGlDesc = "" Then
                            vGlDesc = Left("Vendor " & .Tables(0).Rows(0)!CustCode.ToString & " " & Left(.Tables(0).Rows(0)!CustName.ToString, 20) & " : " & .Tables(0).Rows(0)!ReferenceYour.ToString & " " & .Tables(0).Rows(0)!Comments.ToString, 4000)
                        End If

                        Call GlTrans_Add("C", .Tables(0).Rows(0)!Salesdate.ToString, .Tables(0).Rows(0)!CalendarPeriod.ToString, .Tables(0).Rows(0)!GlPeriod.ToString,
                                         pLedgerCode, .Tables(0).Rows(0)!DocType.ToString, .Tables(0).Rows(0)!DocType.ToString, vDocumentNo, vTransactionID, "",
                                         .Tables(0).Rows(0)!Salesdate.ToString, .Tables(0).Rows(0)!Currency.ToString, vGlDesc, tType, HeaderOriginal, HeaderBase,
                                         pSubLedgerCode, "", "", "",
                                         ContactType, CustCode, "", "", "", "",
                                         pHeader, vCode, "")

                    Case "ARIN"
                        If Trim$(pLedgerCode) = Trim$(vppLedgerAr.Split(";")(0)) Then
                            If vGlDesc = "" Then
                                vGlDesc = Left(Left(.Tables(0).Rows(0)!CustCode.ToString, 10) & " : " & Left(.Tables(0).Rows(0)!CustName.ToString, 20) & " : " & .Tables(0).Rows(0)!Comments.ToString, 4000)
                            End If

                            Call GlTrans_Add("D", .Tables(0).Rows(0)!Salesdate.ToString, .Tables(0).Rows(0)!CalendarPeriod.ToString, .Tables(0).Rows(0)!GlPeriod.ToString,
                                             pLedgerCode, .Tables(0).Rows(0)!DocType.ToString, .Tables(0).Rows(0)!DocType.ToString, vDocumentNo, vTransactionID, "",
                                             .Tables(0).Rows(0)!Salesdate.ToString, .Tables(0).Rows(0)!Currency.ToString, vGlDesc, tType, HeaderOriginal, HeaderBase,
                                             pSubLedgerCode, "", "", "",
                                             ContactType, CustCode, "", "", "", "",
                                             pHeader, vCode, "")


                            If cls07Parameter.Parameter_Retrieve("LEDGER-WITHHOLDING-OUTPUT") <> "" Then
                                Call GlTrans_Add("D", .Tables(0).Rows(0)!Salesdate.ToString, .Tables(0).Rows(0)!CalendarPeriod.ToString, .Tables(0).Rows(0)!GlPeriod.ToString,
                                                 vppLedgerWithHoldingOutput, .Tables(0).Rows(0)!DocType.ToString, .Tables(0).Rows(0)!DocType.ToString, vDocumentNo, vTransactionID, "",
                                                 .Tables(0).Rows(0)!Salesdate.ToString, .Tables(0).Rows(0)!Currency.ToString, vGlDesc, tType,
                                                 .Tables(0).Rows(0)!WHTTaxOriginal.ToString, .Tables(0).Rows(0)!WHTTaxBase.ToString,
                                                 vppSubLedgerWithHoldingOutput, "", "", "",
                                                 ContactType, CustCode, "", "", "", "",
                                                 pHeader, vCode, "")
                            End If
                        Else
                            If vGlDesc = "" Then
                                vGlDesc = Left(.Tables(0).Rows(0)!CustName.ToString, 20) & " : " & .Tables(0).Rows(0)!Comments.ToString
                            End If

                            Call GlTrans_Add("D", .Tables(0).Rows(0)!Salesdate.ToString, .Tables(0).Rows(0)!CalendarPeriod.ToString, .Tables(0).Rows(0)!GlPeriod.ToString,
                                             pLedgerCode, .Tables(0).Rows(0)!DocType.ToString, .Tables(0).Rows(0)!DocType.ToString, vDocumentNo, vTransactionID, "",
                                             .Tables(0).Rows(0)!Salesdate.ToString, .Tables(0).Rows(0)!Currency.ToString, vGlDesc, tType,
                                             HeaderOriginal, HeaderBase,
                                             pSubLedgerCode, "", "", "",
                                             ContactType, CustCode, "", "", "", "",
                                             pHeader, vCode, "")
                        End If
                    Case "PAYV"
                        If vGlDesc = "" Then
                            vGlDesc = Left(.Tables(0).Rows(0)!PaymentToAcc.ToString, 20) & " : " & .Tables(0).Rows(0)!Comments.ToString
                        End If

                        Call GlTrans_Add("C", .Tables(0).Rows(0)!PaymentDate.ToString, .Tables(0).Rows(0)!CalendarPeriod.ToString, .Tables(0).Rows(0)!GlPeriod.ToString,
                                         pLedgerCode, "PAYV", "PAYV", vDocumentNo, vTransactionID, "",
                                         .Tables(0).Rows(0)!PaymentDate.ToString, .Tables(0).Rows(0)!ChequeCurrency.ToString, vGlDesc, tType,
                                         HeaderOriginal, HeaderBase,
                                         pSubLedgerCode, "", "", "",
                                         ContactType, CustCode, "", "", "", "",
                                         pHeader, vCode, "")
                    Case "RECV"
                        If vGlDesc = "" Then
                            vGlDesc = Left(.Tables(0).Rows(0)!ReceiptFromAcc.ToString, 20) & " : " & .Tables(0).Rows(0)!Comments.ToString
                        End If

                        Call GlTrans_Add("D", .Tables(0).Rows(0)!ReceiptDate.ToString, .Tables(0).Rows(0)!CalendarPeriod.ToString, .Tables(0).Rows(0)!GlPeriod.ToString,
                                         pLedgerCode, "RECV", "RECV", vDocumentNo, vTransactionID, "",
                                         .Tables(0).Rows(0)!ReceiptDate.ToString, .Tables(0).Rows(0)!ChequeCurrency.ToString, vGlDesc, tType,
                                         HeaderOriginal, HeaderBase,
                                         pSubLedgerCode, "", "", "",
                                         ContactType, CustCode, "", "", "", "",
                                         pHeader, vCode, "")
                    Case "JRNV"
                End Select
            End If

            ' For Header (COA Update)
            Select Case vModCode
                Case "APIN"
                    If tType = "G" Then
                        HeaderBase = -HeaderBase
                        HeaderOriginal = -HeaderOriginal
                    End If
                Case "ARIN"
                    If tType = "O" Or tType = "R" Then
                        HeaderBase = -HeaderBase
                        HeaderOriginal = -HeaderOriginal
                    End If
                Case "PAYV"
                    If tType = "G" Then
                        HeaderBase = -HeaderBase
                        HeaderOriginal = -HeaderOriginal
                    End If
                Case "RECV"
                    If tType = "O" Or tType = "R" Then
                        HeaderBase = -HeaderBase
                        HeaderOriginal = -HeaderOriginal
                    End If
                Case "JRNV"
            End Select
            Call cls02GL.Coa_Update(pLedgerCode, .Tables(0).Rows(0)!GlPeriod.ToString, HeaderBase, HeaderOriginal, pSubLedgerCode, "")
        End With

        Call cls02Deposit.m02Deposit_UpdateGLStatus(vDocumentNo, vModCode, tType)

DETAIL:
        '''''''''''''''''''''''''''''''''''''''''''''
        'For Detail (Retrieve data for Detail and GST)

        pSql = "select * from " & pDetail & " where VoucherNumber = '" & vDocumentNo & "'"
        If vModCode = "ARIN" And vppSlsInvGlMtd = "SUMM" Then ' ARIN and SUMMIZE, ignore the details
            pSql = "select * from " & pDetail & " where VoucherNumber = '" & vDocumentNo & "' AND SubCode = 'XXXX' "
        End If


        Dim codedet As New List(Of String)
        Dim vTransactionIDdet As New List(Of String)

        pDsDetail = cls00Connection.getDataSet(pSql, vpConnStr)
        ' addd here
        If RowCount(pDsDetail) <= 0 Then Exit Function

        With pDsDetail.Tables(0)
            Dim DsIsDisallow As DataSet
            GSTBase = 0 : GSTOriginal = 0 : GSTBaseDisallowed = 0 : GSTOriginalDisallowed = 0
            Dim SubCodeColumn = "SubCode"
            If vModCode = "JRNV" Then SubCodeColumn = "Sub"
            Dim i As Integer
            For i = 0 To .Rows.Count - 1
                If GetDsValue(pDsDetail, SubCodeColumn, i).ToString = "TXCA" Then Continue For
                vCodeDet = Val(.Rows(i)!Code.ToString)

                If cls07Parameter.Parameter_Retrieve("IAF-ACTIVATE") = "Y" And (vModCode = "APIN" Or vModCode = "ARIN") Then
                    vTransactionID = cls02Accounts.Account_getTransactionID()
                    codedet.Add(GetDsValue(pDsDetail, "code"))
                    vTransactionIDdet.Add(vTransactionID)
                ElseIf cls07Parameter.Parameter_Retrieve("IAF-ACTIVATE") <> "Y" Then
                    vTransactionID = cls02Accounts.Account_getTransactionID()
                End If

                Select Case vModCode
                    Case "APIN", "ARIN"
                        DetailBase = Val(.Rows(i)!ValueBase.ToString)
                        DetailOriginal = Val(.Rows(i)!ValueOriginal.ToString)
                        GSTBase = GSTBase + Val(.Rows(i)!GSTBase.ToString)
                        GSTOriginal = GSTOriginal + Val(.Rows(i)!GSTOriginal.ToString)

                        If vppTaxCountry.ToUpper.Equals("MALAYSIA") Then
                            If .Rows(i)!Gst.ToString <> "" Then
                                DsIsDisallow = cls00Connection.getDataSet("SELECT * FROM m01TaxType WHERE Disallowed = 1 AND TaxType='" & cls00Regional.String_Filter(.Rows(i)!Gst.ToString) & "' ", vpConnStr)
                                If DsIsDisallow.Tables(0).Rows.Count > 0 Then
                                    GSTBaseDisallowed = GSTBaseDisallowed + Val(.Rows(i)!GSTBase.ToString)
                                    GSTOriginalDisallowed = GSTOriginalDisallowed + Val(.Rows(i)!GSTOriginal.ToString)
                                    DsIsDisallow.Clear() : DsIsDisallow.Dispose()

                                    GSTBase = GSTBase - Val(.Rows(i)!GSTBase.ToString)
                                    GSTOriginal = GSTOriginal - Val(.Rows(i)!GSTOriginal.ToString)
                                End If
                            End If
                        ElseIf cls07Parameter.Parameter_Retrieve("IAF-ACTIVATE") = "Y" Then
                            If .Rows(i)!Gst.ToString <> "" And .Rows(i)!SubTaxCode.ToString <> "" Then

                                DsIsDisallow = cls00Connection.getDataSet("SELECT * FROM m01TaxType WHERE Disallowed = 1 AND TaxType='" & cls00Regional.String_Filter(.Rows(i)!Gst.ToString) & "' and TaxCode = '" & cls00Regional.String_Filter(.Rows(i)!SubTaxCode.ToString) & "' ", vpConnStr)
                                If DsIsDisallow.Tables(0).Rows.Count > 0 Then
                                    GSTBaseDisallowed = GSTBaseDisallowed + Val(.Rows(i)!subGSTBase.ToString)
                                    GSTOriginalDisallowed = GSTOriginalDisallowed + Val(.Rows(i)!SubGSTOriginal.ToString)
                                    DsIsDisallow.Clear() : DsIsDisallow.Dispose()
                                End If
                            End If
                            DetailBase = Val(.Rows(i)!subValueBase.ToString)
                            DetailOriginal = Val(.Rows(i)!subValueOriginal.ToString)
                        End If

                    Case "PAYV", "RECV"
                        DetailBase = Val(.Rows(i)!ValueBase.ToString)
                        DetailOriginal = Val(.Rows(i)!ValueOriginal.ToString)
                        GSTBase = GSTBase + Val(.Rows(i)!GSTBase.ToString)
                        GSTOriginal = GSTOriginal + Val(.Rows(i)!GSTOriginal.ToString)

                        If vppTaxCountry.ToUpper.Equals("MALAYSIA") Then
                            If .Rows(i)!Gst.ToString <> "" Then
                                DsIsDisallow = cls00Connection.getDataSet("SELECT * FROM m01TaxType WHERE Disallowed = 1 AND TaxType='" & cls00Regional.String_Filter(.Rows(i)!Gst.ToString) & "' ", vpConnStr)
                                If DsIsDisallow.Tables(0).Rows.Count > 0 Then
                                    GSTBaseDisallowed = GSTBaseDisallowed + Val(.Rows(i)!GSTBase.ToString)
                                    GSTOriginalDisallowed = GSTOriginalDisallowed + Val(.Rows(i)!GSTOriginal.ToString)
                                    DsIsDisallow.Clear() : DsIsDisallow.Dispose()

                                    GSTBase = GSTBase - Val(.Rows(i)!GSTBase.ToString)
                                    GSTOriginal = GSTOriginal - Val(.Rows(i)!GSTOriginal.ToString)
                                End If
                            End If
                        ElseIf cls07Parameter.Parameter_Retrieve("IAF-ACTIVATE") = "Y" Then
                            If .Rows(i)!Gst.ToString <> "" And .Rows(i)!SubTaxCode.ToString <> "" Then

                                DsIsDisallow = cls00Connection.getDataSet("SELECT * FROM m01TaxType WHERE Disallowed = 1 AND TaxType = '" & cls00Regional.String_Filter(.Rows(i)!Gst.ToString) & "' and TaxCode='" & cls00Regional.String_Filter(.Rows(i)!SubTaxCode.ToString) & "'", vpConnStr)
                                If DsIsDisallow.Tables(0).Rows.Count > 0 Then
                                    GSTBaseDisallowed = GSTBaseDisallowed + Val(.Rows(i)!subGSTBase.ToString)
                                    GSTOriginalDisallowed = GSTOriginalDisallowed + Val(.Rows(i)!SubGSTOriginal.ToString)
                                    DsIsDisallow.Clear() : DsIsDisallow.Dispose()
                                End If
                            End If
                            DetailBase = Val(.Rows(i)!subValueBase.ToString)
                            DetailOriginal = Val(.Rows(i)!subValueOriginal.ToString)
                        End If
                        Detail_Add_Chrg = Val(.Rows(i)!Othr_Chg.ToString) '[jiancheng] 20130810 ST201308-032
                        If .Rows(i)!SubCode.ToString = "HPFI" Or .Rows(i)!SubCode.ToString = "HPFS" Or .Rows(i)!SubCode.ToString = "MLIN" Or .Rows(i)!SubCode.ToString = "MLSE" Then '[CHENGWENKAI]ST201305-64 0952 13052013 ADD MLIN MLSE
                            Detail_r78_ppd = Val(.Rows(i)!AppliedBase.ToString) - Val(.Rows(i)!Lte_Pd.ToString) - Val(.Rows(i)!r78_ipd.ToString)
                        Else
                            Detail_r78_ppd = Val(.Rows(i)!r78_ppd.ToString)
                        End If

                        Detail_r78_ipd = Val(.Rows(i)!r78_ipd.ToString)
                        Detail_lte_pd = Val(.Rows(i)!Lte_Pd.ToString)
                        If vModCode.Equals("RECV") Then
                            Detail_Late_Serv_Chrg = Val(.Rows(i)!AddnLateSvcChg.ToString)
                        End If

                        If Not vpMod05130 AndAlso .Rows(i)!SubCode.ToString = "LUMS" Then
                            InterestAmt = cls05LU.pGetLastTransactionSumBalAmtNotThisRecv(.Rows(i)!RefType.ToString, vDocumentNo)
                        End If

                        Rebate = Val(.Rows(i)!Rebate.ToString)

                    Case "JRNV"
                        If Val(.Rows(i)!DebitBase.ToString) <> 0 Then
                            DetailBase = Val(.Rows(i)!DebitBase.ToString)
                            DetailOriginal = Val(.Rows(i)!DebitOriginal.ToString)
                            vTYPE = "D"
                        Else
                            DetailBase = Val(.Rows(i)!CreditBase.ToString)
                            DetailOriginal = Val(.Rows(i)!CreditOriginal.ToString)
                            vTYPE = "C"
                        End If
                        ContactType = .Rows(i)!ContactType.ToString
                        CustCode = .Rows(i)!CustCode.ToString
                End Select

                pSubCode = ""
                pSubCat = ""
                Select Case vModCode
                    ' Get relevant WIP type to store the amount into GL Account instead of the default. GL Account _
                    ' according to the AutoPost checkbox value.
                    Case "ARIN"
                        pSubCode = .Rows(i)!SubCode.ToString
                        pSubCat = .Rows(i)!SubCat.ToString
                    Case "JRNV"
                        pSubCode = .Rows(i)!Sub.ToString
                        pSubCat = .Rows(i)!SubCat.ToString
                    Case Else
                        pSubCode = .Rows(i)!SubCode.ToString
                End Select

                ' For Detail (GL transaction)
                pSubLedgerCode = .Rows(i)!SubLedgerCode.ToString

                Dim vCustName As String
                vCustName = Left(Document_CustName(vModCode, Trim$(.Rows(i)!VoucherNumber.ToString)), 20)

                If vCustName <> "" Then vCustName = vCustName & ":"

                vGlDesc = Get_GoGLDesc(vModCode, pSubCode, vDocumentNo, Str$(.Rows(i)!code.ToString))
                If vGlDesc = "" Then
                    vGlDesc = vCustName & Left(Trim$(Trim$(.Rows(i)!RefType.ToString) & " " & .Rows(i)!Description.ToString), 4000)
                End If

                Dim vContactType As String, vCustCode As String
                Dim vSubRef As String = Get_SubRef(vModCode, pSubCode, Str$(.Rows(i)!code.ToString)) '[jiancheng] 20130629 ST201306-151
                Select Case vModCode
                    Case "APIN"
                        If Trim(.Rows(i)!SubCode.ToString).ToUpper() <> "LINE" Then

                            If cls07Parameter.Parameter_Retrieve("IAF-ACTIVATE") = "Y" Then
                                Dim AppliedBase As Decimal = Format2Value(.Rows(i)!AppliedBase.ToString)
                                Dim AppliedOriginal As Decimal = Format2Value(.Rows(i)!AppliedOriginal.ToString)

                                Dim DsTXCA As DataSet = cls00Connection.getDataSet("Select  * from m02PAyableDet Where SubCode = 'TXCA' and SourceRefSql = " & vCodeDet)
                                If RowCount(DsTXCA) > 0 Then
                                    AppliedOriginal = AppliedOriginal + Format2Value(GetDsValue(DsTXCA, "AppliedOriginal"))
                                    AppliedBase = AppliedBase + Format2Value(GetDsValue(DsTXCA, "AppliedBase"))
                                End If



                                Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!Salesdate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString,
                                                 pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, pDsHeader.Tables(0).Rows(0)!ledgercode.ToString,
                                                 pDsHeader.Tables(0).Rows(0)!DocType.ToString, "APIN", vDocumentNo, vTransactionID,
                                                 .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!Salesdate.ToString, .Rows(i)!Currency.ToString,
                                                 vGlDesc, tType, AppliedOriginal, AppliedBase, pSubLedgerCode, .Rows(i)!CostCode.ToString, .Rows(i)!ItemCode.ToString,
                                                 .Rows(i)!SubType.ToString, ContactType, CustCode, IIf(vpMod0226 = True And IsDBNull(.Rows(i)!GroupId.ToString) = False,
                                                 .Rows(i)!GroupId.ToString, ""), IIf(vpMod0226 = True And IsDBNull(.Rows(i)!DetailID.ToString) = False,
                                                 .Rows(i)!DetailID.ToString, ""),
                                                 .Rows(i)!GrpDetName.ToString, vSubRef, pDetail, vCodeDet, .Rows(i)!InternalBranch.ToString)


                                If RowCount(DsTXCA) > 0 Then

                                    Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!Salesdate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString,
                                                     pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, vppLedgerGstOutput, pDsHeader.Tables(0).Rows(0)!DocType.ToString,
                                                     GetDsValue(DsTXCA, "SubCode"), vDocumentNo, vTransactionID, GetDsValue(DsTXCA, "RefType"),
                                                     pDsHeader.Tables(0).Rows(0)!Salesdate.ToString, GetDsValue(DsTXCA, "Currency"), vGlDesc, tType,
                                                     (Format2Value(GetDsValue(DsTXCA, "subGStOriginal")) * -1),
                                                     (Format2Value(GetDsValue(DsTXCA, "subGStBase")) * -1), pSubLedgerCode, GetDsValue(DsTXCA, "CostCode"),
                                                     GetDsValue(DsTXCA, "ItemCode"), GetDsValue(DsTXCA, "SubType"), ContactType, CustCode,
                                                     IIf(vpMod0226 = True And IsDBNull(GetDsValue(DsTXCA, "GroupId")) = False,
                                                     GetDsValue(DsTXCA, "GroupId"), ""), IIf(vpMod0226 = True And IsDBNull(GetDsValue(DsTXCA, "DetailID")) = False,
                                                     GetDsValue(DsTXCA, "DetailID"), ""),
                                                     GetDsValue(DsTXCA, "GrpDetName"), vSubRef, pDetail, vCodeDet, .Rows(i)!InternalBranch.ToString)
                                End If
                            End If

                            Call GlTrans_Add("D", pDsHeader.Tables(0).Rows(0)!Salesdate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString,
                                pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, .Rows(i)!ledgercode.ToString, pDsHeader.Tables(0).Rows(0)!DocType.ToString, .Rows(i)!SubCode.ToString, vDocumentNo, vTransactionID,
                                .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!Salesdate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType, DetailOriginal,
                                DetailBase, pSubLedgerCode, .Rows(i)!CostCode.ToString, .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString,
                                ContactType, CustCode, IIf(vpMod0226 = True And IsDBNull(.Rows(i)!GroupId.ToString) = False,
                                .Rows(i)!GroupId.ToString, ""), IIf(vpMod0226 = True And IsDBNull(.Rows(i)!DetailID.ToString) = False, .Rows(i)!DetailID.ToString, ""),
                                .Rows(i)!GrpDetName.ToString, vSubRef, pDetail, vCodeDet, .Rows(i)!InternalBranch.ToString)

                        End If

                    Case "ARIN"
                        If Trim(.Rows(i)!SubCode.ToString).ToUpper() <> "LINE" Then

                            Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!Salesdate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString,
                              pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, .Rows(i)!ledgercode.ToString, pDsHeader.Tables(0).Rows(0)!DocType.ToString, .Rows(i)!SubCode.ToString, vDocumentNo, vTransactionID,
                              .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!Salesdate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType, DetailOriginal,
                              DetailBase, pSubLedgerCode, .Rows(i)!CostCode.ToString, .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString,
                              ContactType, CustCode, IIf(vpMod0226 = True And IsDBNull(.Rows(i)!GroupId.ToString) = False,
                              .Rows(i)!GroupId.ToString, ""), IIf(vpMod0226 = True And IsDBNull(.Rows(i)!DetailID.ToString) = False, .Rows(i)!DetailID.ToString, ""),
                              .Rows(i)!GrpDetName.ToString & "", vSubRef, pDetail, vCodeDet, .Rows(i)!InternalBranch.ToString)

                            If cls07Parameter.Parameter_Retrieve("IAF-ACTIVATE") = "Y" Then

                                Call GlTrans_Add("D", pDsHeader.Tables(0).Rows(0)!Salesdate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString,
                              pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, pDsHeader.Tables(0).Rows(0)!ledgercode.ToString, pDsHeader.Tables(0).Rows(0)!DocType.ToString, "ARIN", vDocumentNo, vTransactionID,
                              .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!Salesdate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType, Format2Value(.Rows(i)!AppliedOriginal.ToString),
                              Format2Value(.Rows(i)!AppliedBase.ToString), pSubLedgerCode, .Rows(i)!CostCode.ToString, .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString,
                                ContactType, CustCode, IIf(vpMod0226 = True And IsDBNull(.Rows(i)!GroupId.ToString) = False,
                              .Rows(i)!GroupId.ToString, ""), IIf(vpMod0226 = True And IsDBNull(.Rows(i)!DetailID.ToString) = False, .Rows(i)!DetailID.ToString, ""),
                              .Rows(i)!GrpDetName.ToString, vSubRef, pDetail, vCodeDet, .Rows(i)!InternalBranch.ToString)
                            End If
                        End If

                    Case "PAYV"
                        vContactType = ContactType
                        vCustCode = CustCode
                        If .Rows(i)!ContactType.ToString & "" <> "" Then vContactType = .Rows(i)!ContactType.ToString & ""
                        If .Rows(i)!CustCode.ToString & "" <> "" Then vCustCode = .Rows(i)!CustCode.ToString & ""

                        Select Case pSubCode
                            Case "HPFI", "HPFS" ' HPFI - Installment; HPFS - Settlement
                                Dim Principal_Ledger = BlockDiscountPrincipalLedger(.Rows(i)!RefType)
                                Dim Interest_Ledger = BlockDiscountInterestLedger(.Rows(i)!RefType)
                                Dim LateInt_Ledger = BlockDiscountLateIntLedger(.Rows(i)!RefType)
                                Dim UnearnInt_Ledger = BlockDiscountUnearnIntLedger(.Rows(i)!RefType)
                                Dim SettGainLoss_Ledger = BlockDiscountSettGainLossLedger(.Rows(i)!RefType)
                                ' Settle - Gain / Loss
                                If pSubCode = "HPFS" Then
                                    Call GlTrans_Add("D", pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString,
                                                     pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, Principal_Ledger, "PAYV", .Rows(i)!SubCode.ToString,
                                                     .Rows(i)!VoucherNumber.ToString, vTransactionID, .Rows(i)!RefType.ToString,
                                                     pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, .Rows(i)!Currency.ToString,
                                                     vGlDesc, tType, Detail_r78_ppd, Detail_r78_ppd, pSubLedgerCode, .Rows(i)!CostCode.ToString, .Rows(i)!ItemCode.ToString,
                                                     .Rows(i)!SubType.ToString, vContactType, vCustCode, "", "", "", vSubRef, pDetail, vCodeDet,
                                                     .Rows(i)!InternalBranch.ToString)

                                    ' R78  - Interest
                                    Call GlTrans_Add("D", pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString,
                                                     pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, Interest_Ledger, "PAYV", .Rows(i)!SubCode.ToString,
                                                     .Rows(i)!VoucherNumber.ToString, vTransactionID, .Rows(i)!RefType.ToString,
                                                     pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, .Rows(i)!Currency.ToString,
                                                     vGlDesc, tType, Detail_r78_ipd, Detail_r78_ipd, pSubLedgerCode, .Rows(i)!CostCode.ToString, .Rows(i)!ItemCode.ToString,
                                                     .Rows(i)!SubType.ToString, vContactType, vCustCode, "", "", "", vSubRef, pDetail, vCodeDet,
                                                     .Rows(i)!InternalBranch.ToString)


                                    ' Late - Interest
                                    Call GlTrans_Add("D", pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString,
                                                     pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, LateInt_Ledger, "PAYV", .Rows(i)!SubCode.ToString,
                                                     .Rows(i)!VoucherNumber.ToString, vTransactionID, .Rows(i)!RefType.ToString,
                                                     pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, .Rows(i)!Currency.ToString,
                                                     vGlDesc, tType, Detail_lte_pd, Detail_lte_pd, pSubLedgerCode, .Rows(i)!CostCode.ToString,
                                                     .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode, "", "", "", vSubRef, pDetail, vCodeDet,
                                                     .Rows(i)!InternalBranch.ToString)

                                    Call GlTrans_Add("D", pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString,
                                                     pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, SettGainLoss_Ledger, "PAYV", .Rows(i)!SubCode.ToString,
                                                     .Rows(i)!VoucherNumber.ToString, vTransactionID, .Rows(i)!RefType.ToString,
                                                     pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, .Rows(i)!Currency.ToString,
                                                     vGlDesc, tType, DetailBase - Detail_r78_ppd - Detail_r78_ipd - Detail_lte_pd, DetailBase - Detail_r78_ppd - Detail_r78_ipd - Detail_lte_pd,
                                                     pSubLedgerCode, .Rows(i)!CostCode.ToString,
                                                     .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode, "", "", "", vSubRef, pDetail, vCodeDet,
                                                     .Rows(i)!InternalBranch.ToString)
                                End If

                                If pSubCode = "HPFI" Then


                                    Call GlTrans_Add("D", pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString,
                                                     pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, Principal_Ledger, "PAYV", .Rows(i)!SubCode.ToString,
                                                     .Rows(i)!VoucherNumber.ToString, vTransactionID, .Rows(i)!RefType.ToString,
                                                     pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType,
                                                     Detail_r78_ppd, Detail_r78_ppd, pSubLedgerCode, .Rows(i)!CostCode.ToString, .Rows(i)!ItemCode.ToString,
                                                     .Rows(i)!SubType.ToString, vContactType, vCustCode, "", "", "", vSubRef, pDetail, vCodeDet,
                                                     .Rows(i)!InternalBranch.ToString)

                                    ' R78  - Interest
                                    Call GlTrans_Add("D", pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString,
                                                     pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, Interest_Ledger, "PAYV", .Rows(i)!SubCode.ToString,
                                                     .Rows(i)!VoucherNumber.ToString, vTransactionID, .Rows(i)!RefType.ToString,
                                                     pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType,
                                                     Detail_r78_ipd, Detail_r78_ipd, pSubLedgerCode, .Rows(i)!CostCode.ToString, .Rows(i)!ItemCode.ToString,
                                                     .Rows(i)!SubType.ToString, vContactType, vCustCode, "", "", "", vSubRef, pDetail, vCodeDet,
                                                     .Rows(i)!InternalBranch.ToString)

                                    ' Late - Interest
                                    Call GlTrans_Add("D", pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString,
                                                     pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, LateInt_Ledger, "PAYV", .Rows(i)!SubCode.ToString,
                                                     .Rows(i)!VoucherNumber.ToString, vTransactionID, .Rows(i)!RefType.ToString,
                                                     pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType,
                                                     Detail_lte_pd, Detail_lte_pd, pSubLedgerCode, .Rows(i)!CostCode.ToString, .Rows(i)!ItemCode.ToString,
                                                     .Rows(i)!SubType.ToString, vContactType, vCustCode, "", "", "", vSubRef, pDetail, vCodeDet,
                                                     .Rows(i)!InternalBranch.ToString)

                                    If Principal_Ledger <> "" And UnearnInt_Ledger <> "" And Detail_r78_ppd <> 0 Then
                                        Call GlTrans_Add("D", pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString,
                                                         pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, Principal_Ledger, "PAYV", .Rows(i)!SubCode.ToString,
                                                         .Rows(i)!VoucherNumber.ToString, vTransactionID, .Rows(i)!RefType.ToString,
                                                         pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType,
                                                         Detail_r78_ipd, Detail_r78_ipd, pSubLedgerCode, .Rows(i)!CostCode.ToString, .Rows(i)!ItemCode.ToString,
                                                         .Rows(i)!SubType.ToString, vContactType, vCustCode, "", "", "", vSubRef, pDetail, vCodeDet,
                                                         .Rows(i)!InternalBranch.ToString)

                                        Call GlTrans_Add("D", pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString,
                                                         pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, UnearnInt_Ledger, "PAYV", .Rows(i)!SubCode.ToString,
                                                         .Rows(i)!VoucherNumber.ToString, vTransactionID, .Rows(i)!RefType.ToString,
                                                         pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType,
                                                         -1 * Detail_r78_ipd, -1 * Detail_r78_ipd, pSubLedgerCode, .Rows(i)!CostCode.ToString, .Rows(i)!ItemCode.ToString,
                                                         .Rows(i)!SubType.ToString, vContactType, vCustCode, "", "", "", vSubRef, pDetail, vCodeDet,
                                                         .Rows(i)!InternalBranch.ToString)
                                    End If
                                End If

                                If pSubCode = "HPFS" Then
                                    If Principal_Ledger <> "" And UnearnInt_Ledger <> "" And (DetailBase - Detail_r78_ppd - Detail_lte_pd + Val(.Rows(i)!Rebate.ToString)) <> 0 Then
                                        Call GlTrans_Add("D", pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString,
                                                         pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, Principal_Ledger, "PAYV", .Rows(i)!SubCode.ToString,
                                                         .Rows(i)!VoucherNumber.ToString, vTransactionID, .Rows(i)!RefType.ToString,
                                                         pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType,
                                                         DetailBase - Detail_r78_ppd - Detail_lte_pd + Val(.Rows(i)!Rebate.ToString),
                                                         DetailBase - Detail_r78_ppd - Detail_lte_pd + Val(.Rows(i)!Rebate.ToString),
                                                         pSubLedgerCode, .Rows(i)!CostCode.ToString, .Rows(i)!ItemCode.ToString,
                                                         .Rows(i)!SubType.ToString, vContactType, vCustCode, "", "", "", vSubRef, pDetail, vCodeDet,
                                                         .Rows(i)!InternalBranch.ToString)

                                        Call GlTrans_Add("D", pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString,
                                                         pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, UnearnInt_Ledger, "PAYV", .Rows(i)!SubCode.ToString,
                                                         .Rows(i)!VoucherNumber.ToString, vTransactionID, .Rows(i)!RefType.ToString,
                                                         pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType,
                                                         -1 * (DetailBase - Detail_r78_ppd - Detail_lte_pd + Val(.Rows(i)!Rebate.ToString)),
                                                         -1 * (DetailBase - Detail_r78_ppd - Detail_lte_pd + Val(.Rows(i)!Rebate.ToString)),
                                                         pSubLedgerCode, .Rows(i)!CostCode.ToString, .Rows(i)!ItemCode.ToString,
                                                         .Rows(i)!SubType.ToString, vContactType, vCustCode, "", "", "", vSubRef, pDetail, vCodeDet,
                                                         .Rows(i)!InternalBranch.ToString)
                                    End If
                                End If

                            Case Else
                                If cls07Parameter.Parameter_Retrieve("IAF-ACTIVATE") = "Y" Then
                                    Dim TempDs As DataSet = cls00Connection.getDataSet("Select A.* , B.ReferenceYour From m02PayableDet A Inner JOin  m02Payable B on A.VoucherNumber = B.VoucherNumber where A.VoucherNumber ='" & .Rows(i)!Reftype.ToString & "'")
                                    If RowCount(TempDs) > 0 Then
                                        For j = 0 To RowCount(TempDs) - 1
                                            Dim tempDs1 As DataSet = cls00Connection.getDataSet("Select * From m02GlTransaction where RefTableCode = " & GetDsValue(TempDs, "code", j) & " and CreditBase <> 0 and TransReference = '" & .Rows(i)!Reftype.ToString & "' and SubDist = 'APIN'")
                                            If RowCount(tempDs1) > 0 Then

                                                Dim TransubRef As String = ""

                                                If GetDsValue(TempDs, "ReferenceYour") <> "" Then
                                                    TransubRef = GetDsValue(TempDs, "ReferenceYour")
                                                Else
                                                    TransubRef = .Rows(i)!RefType.ToString
                                                End If

                                                If .Rows(i)!SubCode.ToString = "APIN" Then
                                                    vGlDesc = "Payment For " & GetDsValue(TempDs, "Description", j)
                                                    Dim CreditOriginal As Decimal = Format2Value(GetDsValue(tempDs1, "CreditOriginal"))
                                                    Dim CreditBase As Decimal = Format2Value(GetDsValue(tempDs1, "CreditBase"))
                                                    Dim temp As DataSet = cls00Connection.getDataSet("Select * From m02PAyvDet where SubCode = 'APEX' and RefType = '" & .Rows(i)!Reftype.ToString & "'")
                                                    If RowCount(TempDs) > 0 Then
                                                        CreditOriginal = CreditOriginal + Format2Value(GetDsValue(temp, "UnitOriginal"))
                                                        CreditBase = CreditBase + Format2Value(GetDsValue(temp, "UnitBase"))
                                                    End If

                                                    Call GlTrans_Add("D", pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString,
                                                             pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, .Rows(i)!ledgercode.ToString, "PAYV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, GetDsValue(tempDs1, "TransactionID"),
                                                        TransubRef, pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType,
                                                             Format2Value(GetDsValue(tempDs1, "CreditOriginal")), Format2Value(GetDsValue(tempDs1, "CreditBase")), pSubLedgerCode, .Rows(i)!CostCode.ToString,
                                                             .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode,
                                                             IIf(vpMod0226 = True And IsDBNull(.Rows(i)!GroupId.ToString) = False, .Rows(i)!GroupId.ToString, ""),
                                                             IIf(vpMod0226 = True And IsDBNull(.Rows(i)!DetailID.ToString) = False, .Rows(i)!DetailID.ToString, ""),
                                                             .Rows(i)!GrpDetName.ToString, vSubRef, pDetail, vCodeDet,
                                                            .Rows(i)!InternalBranch.ToString)

                                                    Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString,
                                                           pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, pDsHeader.Tables(0).Rows(0)!ledgercode.ToString, "PAYV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, GetDsValue(tempDs1, "TransactionID"),
                                                          TransubRef, pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType,
                                                           CreditOriginal, CreditBase, pSubLedgerCode, .Rows(i)!CostCode.ToString,
                                                           .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode,
                                                           IIf(vpMod0226 = True And IsDBNull(.Rows(i)!GroupId.ToString) = False, .Rows(i)!GroupId.ToString, ""),
                                                           IIf(vpMod0226 = True And IsDBNull(.Rows(i)!DetailID.ToString) = False, .Rows(i)!DetailID.ToString, ""),
                                                            .Rows(i)!GrpDetName.ToString, vSubRef, pDetail, vCodeDet,
                                                            .Rows(i)!InternalBranch.ToString)

                                                ElseIf .Rows(i)!SubCode.ToString = "APEX" Then
                                                    Dim exgGainLoss As Decimal = 0.00

                                                    exgGainLoss = (Format2Value(GetDsValue(tempDs1, "DebitOriginal")) * Format2Value(pDsHeader.Tables(0).Rows(0)!Bankexchangerate.ToString)) - Format2Value(GetDsValue(tempDs1, "DebitBase"))

                                                    If exgGainLoss >= 0 Then
                                                        vGlDesc = "Realized Exchange Loss"
                                                    Else
                                                        vGlDesc = "Realized Exchange Gain"
                                                    End If

                                                    Call GlTrans_Add("D", pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString,
                                                         pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, .Rows(i)!ledgercode.ToString, "PAYV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, GetDsValue(tempDs1, "TransactionID"),
                                                         .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType,
                                                         exgGainLoss, exgGainLoss, pSubLedgerCode, .Rows(i)!CostCode.ToString,
                                                         .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode,
                                                         IIf(vpMod0226 = True And IsDBNull(.Rows(i)!GroupId.ToString) = False, .Rows(i)!GroupId.ToString, ""),
                                                         IIf(vpMod0226 = True And IsDBNull(.Rows(i)!DetailID.ToString) = False, .Rows(i)!DetailID.ToString, ""),
                                                         .Rows(i)!GrpDetName.ToString, vSubRef, pDetail, vCodeDet,
                                                         .Rows(i)!InternalBranch.ToString)
                                                End If

                                            End If

                                        Next
                                    Else

                                        vGlDesc = .Rows(i)!Description.ToString

                                        vTransactionID = cls02Accounts.Account_getTransactionID

                                        Call GlTrans_Add("D", pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString,
                                              pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, .Rows(i)!ledgercode.ToString, "PAYV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, vTransactionID,
                                              .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType,
                                              DetailOriginal, DetailBase, pSubLedgerCode, .Rows(i)!CostCode.ToString,
                                              .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode,
                                              IIf(vpMod0226 = True And IsDBNull(.Rows(i)!GroupId.ToString) = False, .Rows(i)!GroupId.ToString, ""),
                                              IIf(vpMod0226 = True And IsDBNull(.Rows(i)!DetailID.ToString) = False, .Rows(i)!DetailID.ToString, ""),
                                              .Rows(i)!GrpDetName.ToString, vSubRef, pDetail, vCodeDet,
                                                         .Rows(i)!InternalBranch.ToString)

                                        Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString,
                                              pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, pDsHeader.Tables(0).Rows(0)!ledgercode.ToString, "PAYV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, vTransactionID,
                                              .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType,
                                              DetailOriginal, DetailBase, pSubLedgerCode, .Rows(i)!CostCode.ToString,
                                              .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode,
                                              IIf(vpMod0226 = True And IsDBNull(.Rows(i)!GroupId.ToString) = False, .Rows(i)!GroupId.ToString, ""),
                                              IIf(vpMod0226 = True And IsDBNull(.Rows(i)!DetailID.ToString) = False, .Rows(i)!DetailID.ToString, ""),
                                              .Rows(i)!GrpDetName.ToString, vSubRef, pDetail, vCodeDet,
                                                         .Rows(i)!InternalBranch.ToString)

                                    End If
                                Else
                                    Call GlTrans_Add("D", pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString,
                                pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, .Rows(i)!ledgercode.ToString, "PAYV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, vTransactionID,
                                .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!PaymentDate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType,
                                DetailOriginal, DetailBase, pSubLedgerCode, .Rows(i)!CostCode.ToString,
                                .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode,
                                IIf(vpMod0226 = True And IsDBNull(.Rows(i)!GroupId.ToString) = False, .Rows(i)!GroupId.ToString, ""),
                                IIf(vpMod0226 = True And IsDBNull(.Rows(i)!DetailID.ToString) = False, .Rows(i)!DetailID.ToString, ""),
                                .Rows(i)!GrpDetName.ToString, vSubRef, pDetail, vCodeDet,
                                                         .Rows(i)!InternalBranch.ToString)
                                End If
                        End Select
                    Case "RECV"
                        vContactType = ContactType
                        vCustCode = CustCode
                        If .Rows(i)!ContactType.ToString & "" <> "" Then vContactType = .Rows(i)!ContactType.ToString & ""
                        If .Rows(i)!CustCode.ToString & "" <> "" Then vCustCode = .Rows(i)!CustCode.ToString & ""

                        Select Case pSubCode
                            Case "HPHI", "HPHS" ' HPHI - Installment; HPFS - Settlement
                                ' R78 - Principal debtor
                                Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString,
                                vppLedgerZhpHpprin, "RECV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, vTransactionID, .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, .Rows(i)!Currency.ToString,
                                vGlDesc, tType, Val(.Rows(i)!r78_ppd.ToString), Val(.Rows(i)!r78_ppd.ToString), pSubLedgerCode, .Rows(i)!CostCode.ToString,
                                                 .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode, "", "", "", vSubRef, pDetail, vCodeDet,
                                                         .Rows(i)!InternalBranch.ToString)

                                ' R78 - Interest  earned
                                Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString,
                                vppLedgerZhpHpint, "RECV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, vTransactionID, .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, .Rows(i)!Currency.ToString,
                                vGlDesc, tType, Val(.Rows(i)!r78_ipd.ToString), Val(.Rows(i)!r78_ipd.ToString), pSubLedgerCode, .Rows(i)!CostCode.ToString,
                                                 .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode, "", "", "", vSubRef, pDetail, vCodeDet,
                                                         .Rows(i)!InternalBranch.ToString)

                                ' Late - Interest
                                Dim ltePd As Decimal = Val(.Rows(i)!Lte_Pd.ToString)
                                If cls02GL.LedgerCode_Exist(vppLedgerZhpLteServ, "") Then
                                    Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString,
                                                        vppLedgerZhpLteServ, "RECV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, vTransactionID, .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, .Rows(i)!Currency.ToString,
                                                        vGlDesc, tType, Val(.Rows(i)!AddnLateSvcChg.ToString), Val(.Rows(i)!AddnLateSvcChg.ToString), pSubLedgerCode, .Rows(i)!CostCode.ToString,
                                                        .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode, "", "", "", vSubRef, pDetail, vCodeDet,
                                                        .Rows(i)!InternalBranch.ToString)
                                    ltePd -= Val(.Rows(i)!AddnLateSvcChg.ToString)
                                End If

                                Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString,
                                                        vppLedgerZhpHplte, "RECV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, vTransactionID, .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, .Rows(i)!Currency.ToString,
                                                        vGlDesc, tType, ltePd, ltePd, pSubLedgerCode, .Rows(i)!CostCode.ToString,
                                                        .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode, "", "", "", vSubRef, pDetail, vCodeDet,
                                                        .Rows(i)!InternalBranch.ToString)

                                If Val(.Rows(i)!Othr_Chg.ToString) <> 0 Then
                                    ' Additional Charges 
                                    Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString,
                                    vppLedgerZhpAddChrg, "RECV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, vTransactionID, .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, .Rows(i)!Currency.ToString,
                                    vGlDesc, tType, Val(.Rows(i)!Othr_Chg.ToString), Val(.Rows(i)!Othr_Chg.ToString), pSubLedgerCode, .Rows(i)!CostCode.ToString,
                                                     .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode, "", "", "", vSubRef, pDetail, vCodeDet,
                                                         .Rows(i)!InternalBranch.ToString)
                                End If

                                ' Settle - Gain / Loss
                                If pSubCode = "HPHS" OrElse (pSubCode = "HPHI" AndAlso .Rows(i)!HP_CLOSEACC.ToString = "Y") Then
                                    Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString,
                                    vppLedgerZhpHpsett, "RECV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, vTransactionID, .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, .Rows(i)!Currency.ToString,
                                    vGlDesc, tType, Val(.Rows(i)!AppliedBase.ToString) - Val(.Rows(i)!r78_ppd.ToString) - Val(.Rows(i)!r78_ipd.ToString) - Val(.Rows(i)!Lte_Pd.ToString) - Val(.Rows(i)!Othr_Chg.ToString), Val(.Rows(i)!AppliedBase.ToString) - Val(.Rows(i)!r78_ppd.ToString) - Val(.Rows(i)!r78_ipd.ToString) - Val(.Rows(i)!Lte_Pd.ToString) - Val(.Rows(i)!Othr_Chg.ToString),
                                    pSubLedgerCode, .Rows(i)!CostCode.ToString, .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode, "", "", "",
                                                     vSubRef, pDetail, vCodeDet,
                                                         .Rows(i)!InternalBranch.ToString)
                                End If

                                If pSubCode = "HPHI" Then
                                    If vppLedgerZhpHpprin <> "" And vppLedgerZhpHpIntUnEarn <> "" And Val(.Rows(i)!r78_ipd.ToString) <> 0 Then
                                        Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString,
                                      vppLedgerZhpHpprin, "RECV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, vTransactionID, .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, .Rows(i)!Currency.ToString,
                                      vGlDesc, tType, Val(.Rows(i)!r78_ipd.ToString), Val(.Rows(i)!r78_ipd.ToString), pSubLedgerCode, .Rows(i)!CostCode.ToString,
                                                         .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode, "", "", "",
                                                         vSubRef, pDetail, vCodeDet,
                                                         .Rows(i)!InternalBranch.ToString)

                                        Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString,
                                        vppLedgerZhpHpIntUnEarn, "RECV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, vTransactionID, .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, .Rows(i)!Currency.ToString,
                                        vGlDesc, tType, -Val(.Rows(i)!r78_ipd.ToString), -Val(.Rows(i)!r78_ipd.ToString), pSubLedgerCode, .Rows(i)!CostCode.ToString,
                                                         .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode, "", "", "", vSubRef, pDetail,
                                                         vCodeDet,
                                                         .Rows(i)!InternalBranch.ToString)
                                    End If
                                End If

                                If pSubCode = "HPHS" Then
                                    If vppLedgerZhpHpprin <> "" And vppLedgerZhpHpIntUnEarn <> "" Then
                                        Dim amount As Decimal = 0
                                        If Not Trim(GSHPNewGLCalcForSett).Equals("") AndAlso pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString >= GSHPNewGLCalcForSett Then
                                            amount = Val(.Rows(i)!Inst_Due.ToString) - Val(.Rows(i)!r78_ppd.ToString) + Val(.Rows(i)!Rebate.ToString)
                                        Else
                                            amount = Val(.Rows(i)!AppliedBase.ToString) - Val(.Rows(i)!r78_ppd.ToString) - Val(.Rows(i)!Lte_Pd.ToString) - Val(.Rows(i)!Othr_Chg.ToString) + Val(.Rows(i)!Rebate.ToString)
                                        End If
                                        If amount <> 0 Then
                                            Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString,
                                                            vppLedgerZhpHpprin, "RECV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, vTransactionID, .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, .Rows(i)!Currency.ToString,
                                                            vGlDesc, tType, amount, amount,
                                                            pSubLedgerCode, .Rows(i)!CostCode.ToString, .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType,
                                                            vCustCode, "", "", "", vSubRef, pDetail, vCodeDet,
                                                            .Rows(i)!InternalBranch.ToString)

                                            Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString,
                                                            vppLedgerZhpHpIntUnEarn, "RECV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, vTransactionID, .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, .Rows(i)!Currency.ToString,
                                                            vGlDesc, tType, -1 * amount, -1 * amount,
                                                            pSubLedgerCode, .Rows(i)!CostCode.ToString, .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType,
                                                            vCustCode, "", "", "", vSubRef, pDetail, vCodeDet,
                                                            .Rows(i)!InternalBranch.ToString)
                                        End If

                                    End If
                                End If

                            Case "MLIN", "MLSE" ' MLIN - Installment; MLSE - Settlement

                                ' R78 - Principal debtor
                                Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString,
                                vppLedgerZmlMLprin, "RECV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, vTransactionID, .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, .Rows(i)!Currency.ToString,
                                vGlDesc, tType, Val(.Rows(i)!r78_ppd.ToString), Val(.Rows(i)!r78_ppd.ToString), pSubLedgerCode,
                                                 .Rows(i)!CostCode.ToString, .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode, "", "", "",
                                                 vSubRef, pDetail, vCodeDet,
                                                         .Rows(i)!InternalBranch.ToString)

                                ' R78 - Interest  earned
                                Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString,
                                vppLedgerZmlMLint, "RECV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, vTransactionID, .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, .Rows(i)!Currency.ToString,
                                vGlDesc, tType, Val(.Rows(i)!r78_ipd.ToString), Val(.Rows(i)!r78_ipd.ToString), pSubLedgerCode,
                                                 .Rows(i)!CostCode.ToString, .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode, "", "", "",
                                                 vSubRef, pDetail, vCodeDet,
                                                         .Rows(i)!InternalBranch.ToString)

                                ' Late - Interest
                                Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString,
                                vppLedgerZmlMLlte, "RECV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, vTransactionID, .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, .Rows(i)!Currency.ToString,
                                vGlDesc, tType, Val(.Rows(i)!Lte_Pd.ToString), Val(.Rows(i)!Lte_Pd.ToString), pSubLedgerCode,
                                                 .Rows(i)!CostCode.ToString, .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode, "", "", "",
                                                 vSubRef, pDetail, vCodeDet,
                                                         .Rows(i)!InternalBranch.ToString)

                                If Val(.Rows(i)!Othr_Chg.ToString) <> 0 Then
                                    ' Additional Charges 
                                    Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString,
                                    vppLedgerZmlAddChrg, "RECV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, vTransactionID, .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, .Rows(i)!Currency.ToString,
                                    vGlDesc, tType, Val(.Rows(i)!Othr_Chg.ToString), Val(.Rows(i)!Othr_Chg.ToString), pSubLedgerCode,
                                                     .Rows(i)!CostCode.ToString, .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode, "", "", "",
                                                     vSubRef, pDetail, vCodeDet,
                                                         .Rows(i)!InternalBranch.ToString)
                                End If

                                ' Settle - Gain / Loss
                                If pSubCode = "MLSE" Then
                                    Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString,
                                    vppLedgerZmlMLsett, "RECV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, vTransactionID, .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, .Rows(i)!Currency.ToString,
                                    vGlDesc, tType, Val(.Rows(i)!AppliedBase.ToString) - Val(.Rows(i)!r78_ppd.ToString) - Val(.Rows(i)!r78_ipd.ToString) - Val(.Rows(i)!Lte_Pd.ToString) - Val(.Rows(i)!Othr_Chg.ToString), Val(.Rows(i)!AppliedBase.ToString) - Val(.Rows(i)!r78_ppd.ToString) - Val(.Rows(i)!r78_ipd.ToString) - Val(.Rows(i)!Lte_Pd.ToString) - Val(.Rows(i)!Othr_Chg.ToString),
                                    pSubLedgerCode, .Rows(i)!CostCode.ToString, .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode, "", "", "",
                                                     vSubRef, pDetail, vCodeDet,
                                                         .Rows(i)!InternalBranch.ToString)
                                End If

                            Case "LUMS"
                                If vpMod05130 Then
                                    GoTo recvGoGLNormal
                                End If
                                Dim LUMSIntLedger = ""
                                Dim LuJudgeInt As Decimal = 0
                                Dim sql = "select c.LEDGERCODE, b.DebitBase from m02RecvDet a inner join " & vpSqlDatabaseZW & ".dbo.HPLUTR01 b on b.LU_AC = a.RefType inner join " & vpSqlDatabaseZW88 & ".dbo.HPCTYP88 c on c.SubClass = b.SUBCLASS and b.SubClass='LU-JUDGE-INT'  where VoucherNumber='" & .Rows(i)!VoucherNumber.ToString & "'"
                                Dim dsLedger = cls00Connection.getDataSet(sql)
                                If RowCount(dsLedger) > 0 Then
                                    If GetDsValue(dsLedger, "LEDGERCODE") <> "" Then
                                        LUMSIntLedger = GetDsValue(dsLedger, "LEDGERCODE")
                                        LuJudgeInt = Val(GetDsValue(dsLedger, "DebitBase"))
                                    End If
                                End If
                                dsLedger.Dispose()
                                If DetailBase >= 0 Then 'INDICATE THIS RECV IF IT IS NORMAL OR RETURN CHEQUE
                                    If DetailBase - InterestAmt > 0 Then
                                        Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, vppLedgerZLULteInt, "RECV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, vTransactionID,
                                             .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType, InterestAmt, InterestAmt, "", .Rows(i)!CostCode.ToString, .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode,
                                             IIf(vpMod0226 = True And IsDBNull(.Rows(i)!GroupId.ToString) = False, .Rows(i)!GroupId.ToString, ""),
                                                         IIf(vpMod0226 = True And IsDBNull(.Rows(i)!DetailID.ToString) = False, .Rows(i)!DetailID.ToString, ""),
                                                         .Rows(i)!GrpDetName.ToString, vSubRef, pDetail, vCodeDet,
                                                         .Rows(i)!InternalBranch.ToString)

                                        Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, vppLedgerZLUPrin, "RECV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, vTransactionID,
                                           .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType, DetailOriginal - InterestAmt - LuJudgeInt, DetailBase - InterestAmt - LuJudgeInt, "", .Rows(i)!CostCode.ToString, .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode,
                                           IIf(vpMod0226 = True And IsDBNull(.Rows(i)!GroupId.ToString) = False, .Rows(i)!GroupId.ToString, ""),
                                                         IIf(vpMod0226 = True And IsDBNull(.Rows(i)!DetailID.ToString) = False, .Rows(i)!DetailID.ToString, ""),
                                                         .Rows(i)!GrpDetName.ToString, vSubRef, pDetail, vCodeDet,
                                                         .Rows(i)!InternalBranch.ToString)

                                        If LuJudgeInt <> 0 Then
                                            Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, LUMSIntLedger, "RECV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, vTransactionID,
                                             .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType, LuJudgeInt, LuJudgeInt, "", .Rows(i)!CostCode.ToString, .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode,
                                             IIf(vpMod0226 = True And IsDBNull(.Rows(i)!GroupId.ToString) = False, .Rows(i)!GroupId.ToString, ""),
                                                             IIf(vpMod0226 = True And IsDBNull(.Rows(i)!DetailID.ToString) = False, .Rows(i)!DetailID.ToString, ""),
                                                             .Rows(i)!GrpDetName.ToString, vSubRef, pDetail, vCodeDet,
                                                         .Rows(i)!InternalBranch.ToString)
                                        End If
                                    Else
                                        Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, vppLedgerZLULteInt, "RECV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, vTransactionID,
                                             .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType, DetailOriginal, DetailBase, "", .Rows(i)!CostCode.ToString, .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode,
                                             IIf(vpMod0226 = True And IsDBNull(.Rows(i)!GroupId.ToString) = False, .Rows(i)!GroupId.ToString, ""),
                                                         IIf(vpMod0226 = True And IsDBNull(.Rows(i)!DetailID.ToString) = False, .Rows(i)!DetailID.ToString, ""),
                                                         .Rows(i)!GrpDetName.ToString, vSubRef, pDetail, vCodeDet,
                                                         .Rows(i)!InternalBranch.ToString)
                                    End If
                                Else 'means Return cheque ,So make Interest to be -value
                                    If Math.Abs(DetailBase) - InterestAmt > 0 Then
                                        Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, vppLedgerZLULteInt, "RECV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, vTransactionID,
                                             .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType, (-1 * InterestAmt), (-1 * InterestAmt), "", .Rows(i)!CostCode.ToString, .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode,
                                             IIf(vpMod0226 = True And IsDBNull(.Rows(i)!GroupId.ToString) = False, .Rows(i)!GroupId.ToString, ""),
                                                         IIf(vpMod0226 = True And IsDBNull(.Rows(i)!DetailID.ToString) = False, .Rows(i)!DetailID.ToString, ""),
                                                         .Rows(i)!GrpDetName.ToString, vSubRef, pDetail, vCodeDet,
                                                         .Rows(i)!InternalBranch.ToString)

                                        Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, vppLedgerZLUPrin, "RECV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, vTransactionID,
                                           .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType, DetailOriginal - (-1 * InterestAmt) - LuJudgeInt * -1, DetailBase - (-1 * InterestAmt) - LuJudgeInt * -1, "", .Rows(i)!CostCode.ToString, .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode,
                                           IIf(vpMod0226 = True And IsDBNull(.Rows(i)!GroupId.ToString) = False, .Rows(i)!GroupId.ToString, ""),
                                                         IIf(vpMod0226 = True And IsDBNull(.Rows(i)!DetailID.ToString) = False, .Rows(i)!DetailID.ToString, ""),
                                                         .Rows(i)!GrpDetName.ToString, vSubRef, pDetail, vCodeDet,
                                                         .Rows(i)!InternalBranch.ToString)

                                        If LuJudgeInt <> 0 Then
                                            Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, LUMSIntLedger, "RECV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, vTransactionID,
                                             .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType, LuJudgeInt, LuJudgeInt, "", .Rows(i)!CostCode.ToString, .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode,
                                             IIf(vpMod0226 = True And IsDBNull(.Rows(i)!GroupId.ToString) = False, .Rows(i)!GroupId.ToString, ""),
                                                             IIf(vpMod0226 = True And IsDBNull(.Rows(i)!DetailID.ToString) = False, .Rows(i)!DetailID.ToString, ""),
                                                             .Rows(i)!GrpDetName.ToString, vSubRef, pDetail, vCodeDet,
                                                             .Rows(i)!InternalBranch.ToString)
                                        End If
                                    Else
                                        Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, vppLedgerZLULteInt, "RECV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, vTransactionID,
                                             .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType, DetailOriginal, DetailBase, "", .Rows(i)!CostCode.ToString, .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode,
                                             IIf(vpMod0226 = True And IsDBNull(.Rows(i)!GroupId.ToString) = False, .Rows(i)!GroupId.ToString, ""),
                                                         IIf(vpMod0226 = True And IsDBNull(.Rows(i)!DetailID.ToString) = False, .Rows(i)!DetailID.ToString, ""),
                                                         .Rows(i)!GrpDetName.ToString, vSubRef, pDetail, vCodeDet,
                                                         .Rows(i)!InternalBranch.ToString)
                                    End If
                                End If

                            Case Else   ' Others
recvGoGLNormal:
                                If cls07Parameter.Parameter_Retrieve("IAF-ACTIVATE") = "Y" Then
                                    Dim TempDs As DataSet = cls00Connection.getDataSet("Select * From m02SalesDet where VoucherNumber ='" & .Rows(i)!Reftype.ToString & "'")
                                    If RowCount(TempDs) > 0 Then
                                        For j = 0 To RowCount(TempDs) - 1
                                            Dim tempDs1 As DataSet = cls00Connection.getDataSet("Select * From m02GlTransaction where RefTableCode = " & GetDsValue(TempDs, "code", j) & " and DebitBase <> 0 and TransReference = '" & .Rows(i)!Reftype.ToString & "'")
                                            If RowCount(tempDs1) > 0 Then

                                                If .Rows(i)!SubCode.ToString = "ARIN" Then

                                                    vGlDesc = "Receipt of " & GetDsValue(TempDs, "Description", j)

                                                    Dim DebitValue As Decimal = Format2Value(GetDsValue(tempDs1, "DebitOriginal"))
                                                    Dim DebitBase As Decimal = Format2Value(GetDsValue(tempDs1, "DebitBase"))
                                                    Dim temp As DataSet = cls00Connection.getDataSet("Select * From M02Recvdet where SubCode = 'AREX' and RefType = '" & .Rows(i)!Reftype.ToString & "'")
                                                    If RowCount(TempDs) > 0 Then
                                                        DebitValue = DebitValue + Format2Value(GetDsValue(temp, "UnitOriginal"))
                                                        DebitBase = DebitBase + Format2Value(GetDsValue(temp, "UnitBase"))
                                                    End If

                                                    Call GlTrans_Add("D", pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString,
                                                                    pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, pDsHeader.Tables(0).Rows(0)!ledgercode.ToString, "RECV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, GetDsValue(tempDs1, "TransactionID"),
                                                                    .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType,
                                                                     DebitValue, DebitBase, pSubLedgerCode, .Rows(i)!CostCode.ToString,
                                                                    .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode,
                                                                    IIf(vpMod0226 = True And IsDBNull(.Rows(i)!GroupId.ToString) = False, .Rows(i)!GroupId.ToString, ""),
                                                                    IIf(vpMod0226 = True And IsDBNull(.Rows(i)!DetailID.ToString) = False, .Rows(i)!DetailID.ToString, ""),
                                                                    .Rows(i)!GrpDetName.ToString, vSubRef, pDetail, vCodeDet,
                                                                    .Rows(i)!InternalBranch.ToString)

                                                    Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString,
                                                                    pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, .Rows(i)!ledgercode.ToString, "RECV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, GetDsValue(tempDs1, "TransactionID"),
                                                                    .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType,
                                                                     Format2Value(GetDsValue(tempDs1, "DebitOriginal")), Format2Value(GetDsValue(tempDs1, "DebitBase")), pSubLedgerCode, .Rows(i)!CostCode.ToString,
                                                                    .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode,
                                                                    IIf(vpMod0226 = True And IsDBNull(.Rows(i)!GroupId.ToString) = False, .Rows(i)!GroupId.ToString, ""),
                                                                    IIf(vpMod0226 = True And IsDBNull(.Rows(i)!DetailID.ToString) = False, .Rows(i)!DetailID.ToString, ""),
                                                                    .Rows(i)!GrpDetName.ToString, vSubRef, pDetail, vCodeDet,
                                                                    .Rows(i)!InternalBranch.ToString)

                                                ElseIf .Rows(i)!SubCode.ToString = "AREX" Then
                                                    Dim exgGainLoss As Decimal = 0.00

                                                    exgGainLoss = (Format2Value(GetDsValue(tempDs1, "DebitOriginal")) * Format2Value(pDsHeader.Tables(0).Rows(0)!Bankexchangerate.ToString)) - Format2Value(GetDsValue(tempDs1, "DebitBase"))

                                                    If exgGainLoss >= 0 Then
                                                        vGlDesc = "Realized Exchange Gain"
                                                    Else
                                                        vGlDesc = "Realized Exchange Loss"
                                                    End If

                                                    Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString,
                                                                        pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, .Rows(i)!ledgercode.ToString, "RECV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, GetDsValue(tempDs1, "TransactionID"),
                                                                        .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType,
                                                                       exgGainLoss, exgGainLoss, pSubLedgerCode, .Rows(i)!CostCode.ToString,
                                                                        .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode,
                                                                        IIf(vpMod0226 = True And IsDBNull(.Rows(i)!GroupId.ToString) = False, .Rows(i)!GroupId.ToString, ""),
                                                                        IIf(vpMod0226 = True And IsDBNull(.Rows(i)!DetailID.ToString) = False, .Rows(i)!DetailID.ToString, ""),
                                                                        .Rows(i)!GrpDetName.ToString, vSubRef, pDetail, vCodeDet,
                                                                        .Rows(i)!InternalBranch.ToString)
                                                End If

                                            End If



                                        Next
                                    Else
                                        Dim TransubRef As String = ""
                                        If .Rows(i)!SlsInvRef.ToString <> "" Then
                                            TransubRef = .Rows(i)!SlsInvRef.ToString
                                        Else
                                            TransubRef = .Rows(i)!RefType.ToString
                                        End If

                                        vGlDesc = .Rows(i)!Description.ToString

                                        vTransactionID = cls02Accounts.Account_getTransactionID

                                        Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString,
                                             pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, .Rows(0)!ledgercode.ToString, "RECV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, vTransactionID,
                                            TransubRef, pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType,
                                             DetailOriginal, DetailBase, pSubLedgerCode, .Rows(i)!CostCode.ToString,
                                             .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode,
                                             IIf(vpMod0226 = True And IsDBNull(.Rows(i)!GroupId.ToString) = False, .Rows(i)!GroupId.ToString, ""),
                                             IIf(vpMod0226 = True And IsDBNull(.Rows(i)!DetailID.ToString) = False, .Rows(i)!DetailID.ToString, ""),
                                             .Rows(i)!GrpDetName.ToString, vSubRef, pDetail, vCodeDet,
                                             .Rows(i)!InternalBranch.ToString)

                                        Call GlTrans_Add("D", pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString,
                                             pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, pDsHeader.Tables(0).Rows(0)!ledgercode.ToString, "RECV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, vTransactionID,
                                           TransubRef, pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType,
                                             DetailOriginal, DetailBase, pSubLedgerCode, .Rows(i)!CostCode.ToString,
                                             .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode,
                                             IIf(vpMod0226 = True And IsDBNull(.Rows(i)!GroupId.ToString) = False, .Rows(i)!GroupId.ToString, ""),
                                             IIf(vpMod0226 = True And IsDBNull(.Rows(i)!DetailID.ToString) = False, .Rows(i)!DetailID.ToString, ""),
                                             .Rows(i)!GrpDetName.ToString, vSubRef, pDetail, vCodeDet,
                                             .Rows(i)!InternalBranch.ToString)
                                    End If
                                Else
                                    Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString,
                                                     pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, .Rows(i)!ledgercode.ToString, "RECV", .Rows(i)!SubCode.ToString, .Rows(i)!VoucherNumber.ToString, vTransactionID,
                                                     .Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!ReceiptDate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType,
                                                     DetailOriginal, DetailBase, pSubLedgerCode, .Rows(i)!CostCode.ToString,
                                                     .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, vContactType, vCustCode,
                                                     IIf(vpMod0226 = True And IsDBNull(.Rows(i)!GroupId.ToString) = False, .Rows(i)!GroupId.ToString, ""),
                                                     IIf(vpMod0226 = True And IsDBNull(.Rows(i)!DetailID.ToString) = False, .Rows(i)!DetailID.ToString, ""),
                                                     .Rows(i)!GrpDetName.ToString, vSubRef, pDetail, vCodeDet,
                                                     .Rows(i)!InternalBranch.ToString)
                                End If
                        End Select

                    Case "JRNV"
                        Call GlTrans_Add(vTYPE, pDsHeader.Tables(0).Rows(0)!JournalDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString,
                        pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, .Rows(i)!ledgercode.ToString, "JRNV", .Rows(i)!Sub.ToString, .Rows(i)!VoucherNumber.ToString, vTransactionID, .Rows(i)!RefType.ToString,
                        pDsHeader.Tables(0).Rows(0)!JournalDate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType, DetailOriginal, DetailBase,
                        pSubLedgerCode, .Rows(i)!CostCode.ToString, .Rows(i)!ItemCode.ToString, .Rows(i)!SubType.ToString, ContactType, CustCode,
                        IIf(vpMod0226 = True And IsDBNull(.Rows(i)!GroupId.ToString) = False, .Rows(i)!GroupId.ToString, ""),
                        IIf(vpMod0226 = True And IsDBNull(.Rows(i)!DetailID.ToString) = False, .Rows(i)!DetailID.ToString, ""),
                        .Rows(i)!GrpDetName.ToString, vSubRef, pDetail, vCodeDet,
                        .Rows(i)!InternalBranch.ToString)
                End Select

                ' For Detail (GL transaction)
                Select Case vModCode
                    Case "APIN"
                        If tType = "O" Or tType = "R" Then
                            DetailBase = -DetailBase
                            DetailOriginal = -DetailOriginal
                        End If
                    Case "ARIN"
                        If tType = "G" Then
                            DetailBase = -DetailBase
                            DetailOriginal = -DetailOriginal
                        End If
                    Case "PAYV"
                        If tType = "O" Or tType = "R" Then
                            DetailBase = -DetailBase
                            DetailOriginal = -DetailOriginal

                            Detail_r78_ppd = -Detail_r78_ppd
                            Detail_r78_ipd = -Detail_r78_ipd
                            Detail_lte_pd = -Detail_lte_pd
                            Rebate = -Rebate
                        End If
                    Case "RECV"
                        If tType = "G" Then
                            DetailBase = -DetailBase
                            DetailOriginal = -DetailOriginal

                            Detail_r78_ppd = -Detail_r78_ppd
                            Detail_r78_ipd = -Detail_r78_ipd
                            Detail_lte_pd = -Detail_lte_pd
                            Detail_Late_Serv_Chrg = -Detail_Late_Serv_Chrg
                            Detail_Add_Chrg = -Detail_Add_Chrg
                            Rebate = -Rebate
                            InterestAmt = -InterestAmt ' FOR LUMS USE
                        End If
                    Case "JRNV"
                        If (tType = "G" And vTYPE = "C") Or
                            (tType = "R" And vTYPE = "D") Then
                            DetailBase = -DetailBase
                            DetailOriginal = -DetailOriginal
                        End If
                End Select

                If vModCode = "RECV" And (pSubCode = "HPHI" Or pSubCode = "HPHS") Then ' HP Installment
                    Call cls02GL.Coa_Update(vppLedgerZhpHpprin, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, Detail_r78_ppd, Detail_r78_ppd, pSubLedgerCode, .Rows(i)!InternalBranch.ToString)
                    Call cls02GL.Coa_Update(vppLedgerZhpHpint, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, Detail_r78_ipd, Detail_r78_ipd, pSubLedgerCode, .Rows(i)!InternalBranch.ToString)

                    Dim ltePd As Decimal = Detail_lte_pd
                    If cls02GL.LedgerCode_Exist(vppLedgerZhpLteServ, "") Then
                        Call cls02GL.Coa_Update(vppLedgerZhpLteServ, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, Detail_Late_Serv_Chrg, Detail_Late_Serv_Chrg, pSubLedgerCode, .Rows(i)!InternalBranch.ToString)
                        ltePd -= Detail_Late_Serv_Chrg
                    End If
                    Call cls02GL.Coa_Update(vppLedgerZhpHplte, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, ltePd, ltePd, pSubLedgerCode, .Rows(i)!InternalBranch.ToString)
                    Call cls02GL.Coa_Update(vppLedgerZhpAddChrg, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, Detail_Add_Chrg, Detail_Add_Chrg, pSubLedgerCode, .Rows(i)!InternalBranch.ToString)

                    If pSubCode = "HPHS" Or pSubCode = "HPHI" Then
                        Call cls02GL.Coa_Update(vppLedgerZhpHpsett, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, DetailBase - Detail_r78_ppd - Detail_r78_ipd - Detail_lte_pd - Detail_Add_Chrg,
                        DetailBase - Detail_r78_ppd - Detail_r78_ipd - Detail_lte_pd - Detail_Add_Chrg, pSubLedgerCode, .Rows(i)!InternalBranch.ToString)
                    End If

                    If pSubCode = "HPHI" Then
                        If vppLedgerZhpHpprin <> "" And vppLedgerZhpHpIntUnEarn <> "" And Detail_r78_ipd <> 0 Then
                            Call cls02GL.Coa_Update(vppLedgerZhpHpprin, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, Detail_r78_ipd, Detail_r78_ipd,
                                                    pSubLedgerCode, .Rows(i)!InternalBranch.ToString)
                            Call cls02GL.Coa_Update(vppLedgerZhpHpIntUnEarn, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, -Detail_r78_ipd,
                                                    -Detail_r78_ipd, pSubLedgerCode, .Rows(i)!InternalBranch.ToString)
                        End If
                    End If

                    If pSubCode = "HPHS" Then

                        Dim amount As Decimal = 0
                        If Not Trim(GSHPNewGLCalcForSett).Equals("") AndAlso
                            pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString >= GSHPNewGLCalcForSett Then
                            amount = Val(.Rows(i)!Inst_Due.ToString) - Val(.Rows(i)!r78_ppd.ToString) + Val(.Rows(i)!Rebate.ToString)
                            If tType = "G" Then amount = -1 * amount
                        Else
                            amount = DetailBase - Detail_r78_ppd - Detail_lte_pd - Detail_Add_Chrg + Rebate
                        End If

                        If vppLedgerZhpHpprin <> "" And vppLedgerZhpHpIntUnEarn <> "" And amount <> 0 Then
                            Call cls02GL.Coa_Update(vppLedgerZhpHpprin, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString,
                                                   amount,
                                                  amount, pSubLedgerCode, .Rows(i)!InternalBranch.ToString)
                            Call cls02GL.Coa_Update(vppLedgerZhpHpIntUnEarn,
                                                    pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString,
                                                  -amount,
                                                    -amount,
                                                    pSubLedgerCode, .Rows(i)!InternalBranch.ToString)
                        End If
                    End If
                ElseIf vModCode = "RECV" And (pSubCode = "MLIN" Or pSubCode = "MLSE") Then ' ML Installment Settlement
                    Call cls02GL.Coa_Update(vppLedgerZmlMLprin, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, Detail_r78_ppd,
                                            Detail_r78_ppd, pSubLedgerCode, .Rows(i)!InternalBranch.ToString)
                    Call cls02GL.Coa_Update(vppLedgerZmlMLint, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, Detail_r78_ipd, Detail_r78_ipd,
                                            pSubLedgerCode, .Rows(i)!InternalBranch.ToString)
                    Call cls02GL.Coa_Update(vppLedgerZmlMLlte, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, Detail_lte_pd, Detail_lte_pd,
                                            pSubLedgerCode, .Rows(i)!InternalBranch.ToString)
                    Call cls02GL.Coa_Update(vppLedgerZmlAddChrg, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, Detail_Add_Chrg,
                                            Detail_Add_Chrg, pSubLedgerCode, .Rows(i)!InternalBranch.ToString)

                    If pSubCode = "MLSE" Then
                        Call cls02GL.Coa_Update(vppLedgerZmlMLsett, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString,
                                                DetailBase - Detail_r78_ppd - Detail_r78_ipd - Detail_lte_pd,
                                                DetailBase - Detail_r78_ppd - Detail_r78_ipd - Detail_lte_pd, pSubLedgerCode, .Rows(i)!InternalBranch.ToString)
                    End If
                ElseIf vModCode = "RECV" And pSubCode = "LUMS" Then ' LU CASE
                    If vpMod05130 Then
                        GoTo goGLDetailNormal
                    End If
                    If tType = "G" Then
                        If (-1 * DetailBase) >= 0 Then 'INDICATE THIS RECV IF IT IS NORMAL OR RETURN CHEQUE
                            If (-1 * DetailBase) - (-1 * InterestAmt) > 0 Then
                                Call cls02GL.Coa_Update(vppLedgerZLULteInt, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, InterestAmt, InterestAmt, "", .Rows(i)!InternalBranch.ToString)
                                Call cls02GL.Coa_Update(vppLedgerZLUPrin, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, DetailBase - InterestAmt, DetailOriginal - InterestAmt, "", .Rows(i)!InternalBranch.ToString)
                            Else
                                Call cls02GL.Coa_Update(vppLedgerZLULteInt, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, DetailBase, DetailBase, "", .Rows(i)!InternalBranch.ToString)
                            End If
                        Else 'means Return cheque ,So make Interest to be -value
                            If Math.Abs((-1 * DetailBase)) - (-1 * InterestAmt) > 0 Then ' If (Math.Abs(DetailBase) - (-1 * InterestAmt)) > 0 Then
                                Call cls02GL.Coa_Update(vppLedgerZLULteInt, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, (-1 * InterestAmt), (-1 * InterestAmt), "", .Rows(i)!InternalBranch.ToString)
                                Call cls02GL.Coa_Update(vppLedgerZLUPrin, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, DetailBase - (-1 * InterestAmt), DetailOriginal - (-1 * InterestAmt), "", .Rows(i)!InternalBranch.ToString)
                            Else
                                Call cls02GL.Coa_Update(vppLedgerZLULteInt, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, DetailBase, DetailBase, "", .Rows(i)!InternalBranch.ToString)
                            End If
                        End If
                    Else
                        If DetailBase >= 0 Then 'INDICATE THIS RECV IF IT IS NORMAL OR RETURN CHEQUE
                            If DetailBase - InterestAmt > 0 Then
                                Call cls02GL.Coa_Update(vppLedgerZLULteInt, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, InterestAmt, InterestAmt, "", .Rows(i)!InternalBranch.ToString)
                                Call cls02GL.Coa_Update(vppLedgerZLUPrin, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, DetailBase - InterestAmt, DetailOriginal - InterestAmt, "", .Rows(i)!InternalBranch.ToString)
                            Else
                                Call cls02GL.Coa_Update(vppLedgerZLULteInt, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, DetailBase, DetailBase, "", .Rows(i)!InternalBranch.ToString)
                            End If
                        Else 'means Return cheque ,So make Interest to be -value
                            If Math.Abs(DetailBase) - InterestAmt > 0 Then ' If (Math.Abs(DetailBase) - (-1 * InterestAmt)) > 0 Then
                                Call cls02GL.Coa_Update(vppLedgerZLULteInt, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, (-1 * InterestAmt), (-1 * InterestAmt), "", .Rows(i)!InternalBranch.ToString)
                                Call cls02GL.Coa_Update(vppLedgerZLUPrin, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, DetailBase - (-1 * InterestAmt), DetailOriginal - (-1 * InterestAmt), "", .Rows(i)!InternalBranch.ToString)
                            Else
                                Call cls02GL.Coa_Update(vppLedgerZLULteInt, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, DetailBase, DetailBase, "", .Rows(i)!InternalBranch.ToString)
                            End If
                        End If
                    End If
                ElseIf vModCode = "PAYV" And (pSubCode = "HPFI" Or pSubCode = "HPFS") Then ' BD Installment
                    Call cls02GL.Coa_Update(vppLedgerZbdFnprin, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, Detail_r78_ppd,
                                            Detail_r78_ppd, pSubLedgerCode, .Rows(i)!InternalBranch.ToString)
                    Call cls02GL.Coa_Update(vppLedgerZbdFnint, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, Detail_r78_ipd,
                                            Detail_r78_ipd, pSubLedgerCode, .Rows(i)!InternalBranch.ToString)
                    Call cls02GL.Coa_Update(vppLedgerZbdFnlte, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, Detail_lte_pd,
                                            Detail_lte_pd, pSubLedgerCode, .Rows(i)!InternalBranch.ToString)

                    If pSubCode = "HPFS" Then
                        Call cls02GL.Coa_Update(vppLedgerZbdFnsett, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString,
                                                DetailBase - Detail_r78_ppd - Detail_r78_ipd - Detail_lte_pd,
                                                DetailBase - Detail_r78_ppd - Detail_r78_ipd - Detail_lte_pd,
                                                pSubLedgerCode, .Rows(i)!InternalBranch.ToString)
                    End If

                    If pSubCode = "HPFI" Then
                        If vppLedgerZbdFnprin <> "" And vppLedgerZbdFnIntUnEarn <> "" And Detail_r78_ipd <> 0 Then
                            Call cls02GL.Coa_Update(vppLedgerZbdFnprin, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, Detail_r78_ipd,
                                                    Detail_r78_ipd, pSubLedgerCode, .Rows(i)!InternalBranch.ToString)
                            Call cls02GL.Coa_Update(vppLedgerZbdFnIntUnEarn, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, -Detail_r78_ipd,
                                                    -Detail_r78_ipd, pSubLedgerCode, .Rows(i)!InternalBranch.ToString)
                        End If
                    End If

                    If pSubCode = "HPFS" Then
                        ''ST201806-000125 not balance gl with balance sheet 
                        If vppLedgerZbdFnprin <> "" And vppLedgerZbdFnIntUnEarn <> "" And DetailBase - Detail_r78_ppd - Detail_lte_pd + Rebate <> 0 Then
                            Call cls02GL.Coa_Update(vppLedgerZbdFnprin, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString,
                                                    DetailBase - Detail_r78_ppd - Detail_lte_pd + Rebate,
                                                    DetailBase - Detail_r78_ppd - Detail_lte_pd + Rebate,
                                                    pSubLedgerCode, .Rows(i)!InternalBranch.ToString)
                            Call cls02GL.Coa_Update(vppLedgerZbdFnIntUnEarn, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString,
                                                    -1 * (DetailBase - Detail_r78_ppd - Detail_lte_pd + Rebate),
                                                    -1 * (DetailBase - Detail_r78_ppd - Detail_lte_pd + Rebate),
                                                    pSubLedgerCode, .Rows(i)!InternalBranch.ToString)
                        End If
                    End If

                Else ' Others
goGLDetailNormal:
                    Call cls02GL.Coa_Update(.Rows(i)!ledgercode.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString,
                                            DetailBase, DetailOriginal, pSubLedgerCode, .Rows(i)!InternalBranch.ToString)
                    ' Check if there is setting to for Groups and Details
                    If vpMod0226 = True Then
                        ' Update to m02COAGroup Table *Add in GroupID
                        Call cls02GL.COAGroup_Update(.Rows(i)!ledgercode.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, DetailBase, .Rows(i)!GroupId.ToString,
                          "", pSubLedgerCode, "m02COAGroup")

                        ' Update to m02COAGroupDet Table *Add in GroupID and DetailID
                        Call cls02GL.COAGroup_Update(.Rows(i)!ledgercode.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, DetailBase, .Rows(i)!GroupId.ToString,
                          .Rows(i)!DetailID.ToString, pSubLedgerCode, "m02COAGroupDet")
                    End If
                End If

                ' Update 12Project if Sub Code = 'PROJ'
                If pSubCode = "PROJ" Then
                    If vModCode = "ARIN" Then
                        If pDsHeader.Tables(0).Rows(0)!AutoPost = False Then
                            pWipType = "BilledAmount"  ' Set to default amount field
                        Else
                            ' Get the WIP string to set amount into WIP field in future
                            ' Using function to get WIP string
                            pWipType = Trim$(.Rows(i)!SubType.ToString)
                            pWipType = cls12Project.m12Project_WIPType(pWipType, "WIP")
                        End If
                    ElseIf vModCode = "JRNV" Then
                        If .Rows(i)!TrCode.ToString = "MATR" Then
                            pWipType = Trim$(.Rows(i)!SubType.ToString)
                            pWipType = cls12Project.m12Project_WIPType(pWipType, "WIP")
                        Else
                            pWipType = Trim$(.Rows(i)!SubType.ToString)
                            pWipType = cls12Project.m12Project_WIPType(pWipType, pSubCat)
                        End If
                    Else
                        pWipType = Trim$(.Rows(i)!SubType.ToString)
                        pWipType = cls12Project.m12Project_WIPType(pWipType, pSubCat)
                    End If

                    If pWipType <> "" Then
                        If vModCode <> "JRNV" Then ' + / - according to Go or UnGo
                            ProjDetailBase = DetailBase
                        Else  ' Jrnv is an exception
                            ProjDetailBase = DetailBase
                        End If

                        Call cls12Project.m12Project_UpdateWIP(.Rows(i)!RefType.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, pWipType, ProjDetailBase)
                    End If
                End If
            Next i
        End With

        ' For Detail (Retrieve data for Detail and GST)
        If vModCode = "ARIN" And vppSlsInvGlMtd = "SUMM" Then ' ARIN and SUMMIZE, summarize the details
            pSql = "SELECT SubCode,LedgerCode,SubLedgerCode,InternalBranch , Currency, MIN(code) AS Code, " _
                 & "SUM(ValueBase) AS ValueBase, SUM(ValueOriginal) AS ValueOriginal, SUM(GstBase) AS GstBase, " _
                 & "SUM(GstOriginal) AS GstOriginal FROM " & pDetail & " WHERE VoucherNumber = '" & vDocumentNo & "' " _
                 & "GROUP BY SubCode, LedgerCode, SubLedgerCode,InternalBranch,  Currency "
            pDsDetail = cls00Connection.getDataSet(pSql, vpConnStr)
            If RowCount(pDsDetail) > 0 Then
                With pDsDetail.Tables(0)
                    Dim i As Integer
                    For i = 0 To .Rows.Count - 1
                        Select Case vModCode
                            Case "ARIN"
                                DetailBase = Val(.Rows(i)!ValueBase.ToString)
                                DetailOriginal = Val(.Rows(i)!ValueOriginal.ToString)
                                GSTBase = GSTBase + Val(.Rows(i)!GSTBase.ToString)
                                GSTOriginal = GSTOriginal + Val(.Rows(i)!GSTOriginal.ToString)
                        End Select

                        ' For Detail (GL transaction)
                        pSubLedgerCode = .Rows(i)!SubLedgerCode.ToString
                        Dim vCustName As String

                        vCustName = Left(Document_CustName(vModCode, Trim$(pDsHeader.Tables(0).Rows(0)!VoucherNumber.ToString)), 20)
                        If vCustName <> "" Then vCustName = vCustName & ":"
                        vGlDesc = cls02GL.COA_LedgerName(.Rows(i)!LedgerCode.ToString, .Rows(i)!SubLedgerCode.ToString)

                        Dim vSubRef As String = Get_SubRef(vModCode, GetDsValue(pDsDetail, "SubCode"), Str$(.Rows(i)!code.ToString))
                        Select Case vModCode
                            Case "ARIN"
                                Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!SalesDate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString,
                                                 pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, pDsHeader.Tables(0).Rows(0)!LedgerCode.ToString,
                                                 pDsHeader.Tables(0).Rows(0)!DocType.ToString, .Rows(i)!SubCode.ToString, vDocumentNo,
                                                 vTransactionID, "", pDsHeader.Tables(0).Rows(0)!SalesDate.ToString,
                                                 .Rows(i)!Currency.ToString, vGlDesc, tType, DetailOriginal, DetailBase,
                                                 pSubLedgerCode, "", "", "", ContactType, CustCode, "", "", "", vSubRef,
                                                 "ARIN_SUMM", 0, "")
                        End Select

                        ' For Detail (GL transaction)
                        Select Case vModCode
                            Case "ARIN"
                                If tType = "G" Then
                                    DetailBase = -DetailBase
                                    DetailOriginal = -DetailOriginal
                                End If
                        End Select

                        Call cls02GL.Coa_Update(.Rows(i)!ledgercode.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString,
                                                DetailBase, DetailOriginal, pSubLedgerCode, "")

                    Next i
                End With
            End If
        End If

        If cls07Parameter.Parameter_Retrieve("IAF-ACTIVATE") = "Y" Then
            If vModCode = "APIN" Then
                pSql = "SELECT * FROM " & pDetail & " WHERE VoucherNumber = '" & vDocumentNo & "' and SubCode <> 'TXCA' "
                pDsDetail = cls00Connection.getDataSet(pSql, vpConnStr)
            End If
            If RowCount(pDsDetail) > 0 Then
                With pDsDetail.Tables(0)
                    Dim i As Integer
                    For i = 0 To codedet.Count - 1
                        vTransactionID = vTransactionIDdet(i)

                        Select Case vModCode
                            Case "APIN", "PAYV"
                                Call cls02GL.Coa_Update(vppLedgerGstInput, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, GSTBase,
                                                        GSTOriginal, vppSubLedgerGstInput, .Rows(i)!InternalBranch.ToString)
                            Case "ARIN", "RECV"
                                Call cls02GL.Coa_Update(vppLedgerGstOutput, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, GSTBase,
                                                        GSTOriginal, vppSubLedgerGstOutput, .Rows(i)!InternalBranch.ToString)
                        End Select

                        ' GST Disallowed 
                        If (cls07Parameter.Parameter_Retrieve("IAF-ACTIVATE") = "Y" OrElse vppTaxCountry.ToUpper.Equals("MALAYSIA")) And GSTBaseDisallowed <> 0 And GSTOriginalDisallowed <> 0 Then
                            Select Case vModCode
                                Case "APIN", "PAYV"
                                    pSubCode = "GSTI"
                                Case "ARIN", "RECV"
                                    pSubCode = "GSTO"
                            End Select

                            Dim RDsLedgerDisallowed As DataSet
                            Dim LedgerDisalloewd As String

                            LedgerDisalloewd = ""
                            RDsLedgerDisallowed = cls00Connection.getDataSet("SELECT Value FROM m07Parameter WHERE Name = 'LDER-GST-DISALLOW-IN' ", vpConnStr)

                            If RDsLedgerDisallowed.Tables(0).Rows.Count > 0 Then
                                LedgerDisalloewd = RDsLedgerDisallowed.Tables(0).Rows(0)!Value.ToString
                            End If

                            RDsLedgerDisallowed.Clear() : RDsLedgerDisallowed.Dispose()

                            vGlDesc = Get_GoGLDesc(vModCode, pSubCode, vDocumentNo)
                            If vGlDesc = "" Then vGlDesc = .Rows(i)!Comments.ToString

                            pSubLedgerCode = ""

                            Select Case vModCode
                                Case "APIN"
                                    Call GlTrans_Add("D", pDsHeader.Tables(0).Rows(0)!Salesdate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString,
                                                 LedgerDisalloewd, pDsHeader.Tables(0).Rows(0)!DocType.ToString, .Rows(i)!SubCode.ToString,
                                                 vDocumentNo, vTransactionID, "", pDsHeader.Tables(0).Rows(0)!Salesdate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType,
                                                 GSTOriginalDisallowed, GSTBaseDisallowed, pSubLedgerCode, "", "", "",
                                                 ContactType, CustCode, "", "", "", "",
                                                 pDetail, vCodeDet, .Rows(i)!InternalBranch.ToString)
                                Case "ARIN"
                                    Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!Salesdate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString,
                                                 LedgerDisalloewd, pDsHeader.Tables(0).Rows(0)!DocType.ToString, pDsHeader.Tables(0).Rows(0)!SubCode.ToString,
                                                 vDocumentNo, vTransactionID, "", pDsHeader.Tables(0).Rows(0)!Salesdate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType,
                                                 GSTOriginalDisallowed, GSTBaseDisallowed, pSubLedgerCode, "", "", "",
                                                 ContactType, CustCode, "", "", "", "",
                                                 pDetail, vCodeDet, .Rows(i)!InternalBranch.ToString)

                            End Select

                            ' GST + or -
                            Select Case vModCode
                                Case "APIN"
                                    If tType = "O" Or tType = "R" Then
                                        GSTBase = -GSTBase
                                        GSTOriginal = -GSTOriginal
                                    End If
                                Case "ARIN"
                                    If tType = "G" Then
                                        GSTBase = -GSTBase
                                        GSTOriginal = -GSTOriginal
                                    End If
                            End Select

                            Select Case vModCode
                                Case "APIN", "PAYV"
                                    Call cls02GL.Coa_Update(LedgerDisalloewd, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, GSTBaseDisallowed,
                                                            GSTOriginalDisallowed, "", .Rows(i)!InternalBranch.ToString)
                                Case "ARIN", "RECV"
                                    Call cls02GL.Coa_Update(vppLedgerGstOutput, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, GSTBaseDisallowed, GSTOriginalDisallowed, vppSubLedgerGstOutput, .Rows(i)!InternalBranch.ToString)
                            End Select
                        Else
                            ' GLDesc for GST
                            Select Case vModCode
                                Case "APIN", "PAYV"
                                    pSubCode = "GSTI"
                                Case "ARIN", "RECV"
                                    pSubCode = "GSTO"
                            End Select

                            vGlDesc = Get_GoGLDesc(vModCode, pSubCode, vDocumentNo)
                            If vGlDesc = "" Then vGlDesc = .Rows(i)!Comments.ToString

                            pSubLedgerCode = ""

                            Select Case vModCode
                                Case "APIN"
                                    Call GlTrans_Add("D", pDsHeader.Tables(0).Rows(0)!Salesdate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString,
                                                 vppLedgerGstInput, pDsHeader.Tables(0).Rows(0)!DocType.ToString, .Rows(i)!SubCode.ToString,
                                                 vDocumentNo, vTransactionID, "", pDsHeader.Tables(0).Rows(0)!Salesdate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType,
                                                 .Rows(i)!GSTOriginal, .Rows(i)!GSTBase, vppSubLedgerGstInput, "", "", "",
                                                 ContactType, CustCode, "", "", "", "",
                                                 pDetail, vCodeDet, .Rows(i)!InternalBranch.ToString)

                                Case "ARIN"
                                    Call GlTrans_Add("C", pDsHeader.Tables(0).Rows(0)!Salesdate.ToString, pDsHeader.Tables(0).Rows(0)!CalendarPeriod.ToString, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString,
                                                 vppLedgerGstOutput, pDsHeader.Tables(0).Rows(0)!DocType.ToString, .Rows(i)!SubCode.ToString,
                                                 vDocumentNo, vTransactionID, "", pDsHeader.Tables(0).Rows(0)!Salesdate.ToString, .Rows(i)!Currency.ToString, vGlDesc, tType,
                                                 .Rows(i)!GSTOriginal, .Rows(i)!GSTBase, vppSubLedgerGstOutput, "", "", "",
                                                 ContactType, CustCode, "", "", "", "",
                                                 pDetail, vCodeDet, .Rows(i)!InternalBranch.ToString)

                            End Select

                            ' GST + or -
                            Select Case vModCode
                                Case "APIN"
                                    If tType = "O" Or tType = "R" Then
                                        GSTBase = -GSTBase
                                        GSTOriginal = -GSTOriginal
                                    End If
                                Case "ARIN"
                                    If tType = "G" Then
                                        GSTBase = -GSTBase
                                        GSTOriginal = -GSTOriginal
                                    End If


                            End Select
                        End If

                        If tType = "G" Then
                            If cls00Connection.UpdateData("UPDATE " & pHeader & " SET GlStatus = 'G' WHERE VoucherNumber = '" & vDocumentNo & "' ", vpConnStr) = False Then
                                MsgBox("GL ERROR")
                            End If
                        Else
                            If cls00Connection.UpdateData("UPDATE " & pHeader & " SET GlStatus = 'O' WHERE VoucherNumber = '" & vDocumentNo & "' ", vpConnStr) = False Then
                                MsgBox("GL ERROR")
                            End If
                        End If
                    Next

                End With
            End If
        Else
            ' For GST
            With pDsHeader.Tables(0).Rows(0)

                ' GLDesc for GST
                Select Case vModCode
                    Case "APIN", "PAYV"
                        pSubCode = "GSTI"
                    Case "ARIN", "RECV"
                        pSubCode = "GSTO"
                End Select

                vGlDesc = Get_GoGLDesc(vModCode, pSubCode, vDocumentNo)
                If vGlDesc = "" Then vGlDesc = !Comments.ToString

                pSubLedgerCode = ""

                Select Case vModCode
                    Case "APIN"
                        Call GlTrans_Add("D", !Salesdate.ToString, !CalendarPeriod.ToString, !GlPeriod.ToString, vppLedgerGstInput, !DocType.ToString, !DocType.ToString,
                                         vDocumentNo, vTransactionID, "", !Salesdate.ToString, !Currency.ToString, vGlDesc, tType,
                                         GSTOriginal, GSTBase, vppSubLedgerGstInput, "", "", "",
                                         ContactType, CustCode, "", "", "", "",
                                         pHeader, vCode, "")

                    Case "ARIN"
                        Call GlTrans_Add("C", !Salesdate.ToString, !CalendarPeriod.ToString, !GlPeriod.ToString, vppLedgerGstOutput, !DocType.ToString, !DocType.ToString,
                                         vDocumentNo, vTransactionID, "", !Salesdate.ToString, !Currency.ToString, vGlDesc, tType,
                                         GSTOriginal, GSTBase, vppSubLedgerGstOutput, "", "", "",
                                         ContactType, CustCode, "", "", "", "",
                                         pHeader, vCode, "")

                    Case "PAYV"
                        Call GlTrans_Add("D", !PaymentDate.ToString, !CalendarPeriod.ToString, !GlPeriod.ToString, vppLedgerGstInput, "PAYV", "PAYV",
                                         vDocumentNo, vTransactionID, "", !PaymentDate.ToString, !ChequeCurrency.ToString, vGlDesc, tType,
                                         GSTOriginal, GSTBase, vppSubLedgerGstInput, "", "", "",
                                         ContactType, CustCode, "", "", "", "",
                                         pHeader, vCode, "")

                    Case "RECV"
                        Call GlTrans_Add("C", !ReceiptDate.ToString, !CalendarPeriod.ToString, !GlPeriod.ToString, vppLedgerGstOutput, "RECV", "RECV",
                                         vDocumentNo, vTransactionID, "", !ReceiptDate.ToString, !ChequeCurrency.ToString, vGlDesc, tType,
                                         GSTOriginal, GSTBase, vppSubLedgerGstOutput, "", "", "",
                                         ContactType, CustCode, "", "", "", "",
                                         pHeader, vCode, "")
                    Case "JRNV"
                End Select

                ' GST + or -
                Select Case vModCode
                    Case "APIN"
                        If tType = "O" Or tType = "R" Then
                            GSTBase = -GSTBase
                            GSTOriginal = -GSTOriginal
                        End If
                    Case "ARIN"
                        If tType = "G" Then
                            GSTBase = -GSTBase
                            GSTOriginal = -GSTOriginal
                        End If
                    Case "PAYV"
                        If tType = "O" Or tType = "R" Then
                            GSTBase = -GSTBase
                            GSTOriginal = -GSTOriginal
                        End If
                    Case "RECV"
                        If tType = "G" Then
                            GSTBase = -GSTBase
                            GSTOriginal = -GSTOriginal
                        End If
                    Case "JRNV"

                End Select

                Select Case vModCode
                    Case "APIN", "PAYV"
                        Call cls02GL.Coa_Update(vppLedgerGstInput, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, GSTBase, GSTOriginal,
                                                vppSubLedgerGstInput, "")
                    Case "ARIN", "RECV"
                        Call cls02GL.Coa_Update(vppLedgerGstOutput, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, GSTBase, GSTOriginal,
                             vppSubLedgerGstOutput, "")
                End Select

                ' GST Disallowed 
                If (cls07Parameter.Parameter_Retrieve("IAF-ACTIVATE") = "Y" OrElse vppTaxCountry.ToUpper.Equals("MALAYSIA")) And GSTBaseDisallowed <> 0 And GSTOriginalDisallowed <> 0 Then
                    Select Case vModCode
                        Case "APIN", "PAYV"
                            pSubCode = "GSTI"
                        Case "ARIN", "RECV"
                            pSubCode = "GSTO"
                    End Select

                    Dim RDsLedgerDisallowed As DataSet
                    Dim LedgerDisalloewd As String

                    LedgerDisalloewd = ""
                    RDsLedgerDisallowed = cls00Connection.getDataSet("SELECT Value FROM m07Parameter WHERE Name = 'LDER-GST-DISALLOW-IN' ", vpConnStr)

                    If RDsLedgerDisallowed.Tables(0).Rows.Count > 0 Then
                        LedgerDisalloewd = RDsLedgerDisallowed.Tables(0).Rows(0)!Value.ToString
                    End If

                    RDsLedgerDisallowed.Clear() : RDsLedgerDisallowed.Dispose()

                    vGlDesc = Get_GoGLDesc(vModCode, pSubCode, vDocumentNo)
                    If vGlDesc = "" Then vGlDesc = !Comments.ToString

                    pSubLedgerCode = ""

                    Select Case vModCode
                        Case "APIN"
                            Call GlTrans_Add("D", !Salesdate.ToString, !CalendarPeriod.ToString, !GlPeriod.ToString, LedgerDisalloewd, !DocType.ToString, !DocType.ToString,
                                             vDocumentNo, vTransactionID, "", !Salesdate.ToString, !Currency.ToString, vGlDesc, tType,
                                             GSTOriginalDisallowed, GSTBaseDisallowed, pSubLedgerCode, "", "", "",
                                             ContactType, CustCode, "", "", "", "",
                                             pHeader, vCode, "")

                        Case "ARIN"
                            Call GlTrans_Add("C", !Salesdate.ToString, !CalendarPeriod.ToString, !GlPeriod.ToString, LedgerDisalloewd, !DocType.ToString, !DocType.ToString,
                                             vDocumentNo, vTransactionID, "", !Salesdate.ToString, !Currency.ToString, vGlDesc, tType,
                                             GSTOriginalDisallowed, GSTBaseDisallowed, pSubLedgerCode, "", "", "",
                                             ContactType, CustCode, "", "", "", "",
                                             pHeader, vCode, "")

                        Case "PAYV"
                            Call GlTrans_Add("D", !PaymentDate.ToString, !CalendarPeriod.ToString, !GlPeriod.ToString, LedgerDisalloewd, "PAYV", "PAYV",
                                             vDocumentNo, vTransactionID, "", !PaymentDate.ToString, !ChequeCurrency.ToString, vGlDesc, tType,
                                             GSTOriginalDisallowed, GSTBaseDisallowed, pSubLedgerCode, "", "", "",
                                             ContactType, CustCode, "", "", "", "",
                                             pHeader, vCode, "")
                        Case "RECV"
                            Call GlTrans_Add("C", !ReceiptDate.ToString, !CalendarPeriod.ToString, !GlPeriod.ToString, LedgerDisalloewd, "RECV", "RECV",
                                             vDocumentNo, vTransactionID, "", !ReceiptDate.ToString, !ChequeCurrency.ToString, vGlDesc, tType,
                                             GSTOriginalDisallowed, GSTBaseDisallowed, pSubLedgerCode, "", "", "", ContactType, CustCode, "", "", "", "",
                                             pHeader, vCode, "")
                        Case "JRNV"
                    End Select

                    ' GST + or -
                    Select Case vModCode
                        Case "APIN"
                            If tType = "O" Or tType = "R" Then
                                GSTBase = -GSTBase
                                GSTOriginal = -GSTOriginal
                            End If
                        Case "ARIN"
                            If tType = "G" Then
                                GSTBase = -GSTBase
                                GSTOriginal = -GSTOriginal
                            End If
                        Case "PAYV"
                            If tType = "O" Or tType = "R" Then
                                GSTBaseDisallowed = -GSTBaseDisallowed
                                GSTOriginalDisallowed = -GSTOriginalDisallowed
                            End If
                        Case "RECV"
                            If tType = "G" Then
                                GSTBase = -GSTBase
                                GSTOriginal = -GSTOriginal
                            End If
                        Case "JRNV"

                    End Select

                    Select Case vModCode
                        Case "APIN", "PAYV"
                            Call cls02GL.Coa_Update(LedgerDisalloewd, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, GSTBaseDisallowed,
                                                    GSTOriginalDisallowed, "", "")
                        Case "ARIN", "RECV"
                            Call cls02GL.Coa_Update(vppLedgerGstOutput, pDsHeader.Tables(0).Rows(0)!GlPeriod.ToString, GSTBaseDisallowed,
                                                    GSTOriginalDisallowed, vppSubLedgerGstOutput, "")
                    End Select
                End If

                If tType = "G" Then
                    If cls00Connection.UpdateData("UPDATE " & pHeader & " SET GlStatus = 'G' WHERE VoucherNumber = '" & vDocumentNo & "' ", vpConnStr) = False Then
                        MsgBox("GL ERROR")
                    End If
                Else
                    If cls00Connection.UpdateData("UPDATE " & pHeader & " SET GlStatus = 'O' WHERE VoucherNumber = '" & vDocumentNo & "' ", vpConnStr) = False Then
                        MsgBox("GL ERROR")
                    End If
                End If
            End With
        End If

        If vppUnGoRemoveGLTransaction Then
            If tType = "O" Or tType = "R" Then
                cls00Connection.UpdateData("DELETE FROM m02GlTransaction WHERE TransReference = '" & vDocumentNo & "' ", vpConnStr)
            End If
        End If
        GlTrans_Common = True
        pDsHeader.Clear()
        pDsHeader.Dispose()
        pDsDetail.Clear()
        pDsDetail.Dispose()
    End Function

    ' Retrieve GoGL Desription based on module,subcode, voucher number and unique_Code_of_detail_table
    Public Function Get_GoGLDesc(ByVal vModule As String, ByVal vSubCode As String, ByVal vVoucherNo As String, Optional ByVal vCodeDetail As String = "") As String
        Get_GoGLDesc = ""

        Dim sDesc As String = ""
        Dim sTblHeader As String = ""
        Dim sFld As String = ""
        Dim sTblDetail As String = ""
        Dim sSQL As String
        Dim ds As DataSet = Nothing

        Select Case UCase$(vModule)
            Case "JRNV"
                sTblHeader = "m02Jrnv"
                sTblDetail = "m02JrnvDet"

                Select Case vSubCode
                    Case "JRNV"
                        sFld = vppJrnvGoGLJrnv
                    Case "DIST"
                        sFld = vppJrnvGoGLDist
                    Case "APIN"
                        sFld = vppJrnvGOGLApin
                    Case "APLD"
                        sFld = vppJrnvGoGLApld
                    Case "GSTI"
                        sFld = vppJrnvGoGLGsti
                End Select

            Case "PAYV"
                sTblHeader = "m02Payv"
                sTblDetail = "m02PayvDet"

                Select Case vSubCode
                    Case "PAYV"
                        sFld = vppPayvGoGLPayv
                    Case "DIST"
                        sFld = vppPayvGoGLDist
                    Case "APIN"
                        sFld = vppPayvGOGLApin
                    Case "APLD"
                        sFld = vppPAYVGoGLApld
                    Case "GSTI"
                        sFld = vppPayvGoGLGsti
                    Case "VEPU"
                        sFld = vppPayvGoGLVepu
                    Case "VESL"
                        sFld = vppPayvGoGLVesl
                    Case "VECM"
                        sFld = vppPayvGoGLVecm
                    Case "VEST"
                        sFld = vppPayvGoGLVest
                End Select

            Case "RECV"
                sTblHeader = "m02Recv"
                sTblDetail = "m02RecvDet"

                Select Case vSubCode
                    Case "RECV"
                        sFld = vppRecvGoGLRecv
                    Case "DIST"
                        sFld = vppRecvGoGLDist
                    Case "ARIN"
                        sFld = vppRecvGoGLArin
                    Case "ARLD"
                        sFld = vppRecvGoGLArld
                    Case "GSTO"
                        sFld = vppRecvGoGLGsto
                    Case "VEPU"
                        sFld = vppRecvGoGLVepu
                    Case "VESL"
                        sFld = vppRecvGoGLVesl
                    Case "VECM"
                        sFld = vppRecvGoGLVecm
                    Case "VEST"
                        sFld = vppRecvGoGLVest
                End Select

            Case "ARIN"
                sTblHeader = "m02Sales"
                sTblDetail = "m02SalesDet"

                Select Case vSubCode
                    Case "ARIN"
                        sFld = vppArinGoGLArin
                    Case "DIST"
                        sFld = vppArinGoGLDist
                    Case "STCK"
                        sFld = vppArinGoGLStck
                    Case "GSTO"
                        sFld = vppArinGoGLGsto
                End Select

            Case "APIN"
                sTblHeader = "m02Payable"
                sTblDetail = "m02PayableDet"

                Select Case vSubCode
                    Case "APIN"
                        sFld = vppApinGoGLApin
                    Case "DIST"
                        sFld = vppApinGoGLDist
                    Case "GRNT"
                        sFld = vppApinGoGLGrnt
                    Case "GSTI"
                        sFld = vppApinGoGLGsti
                End Select
        End Select

        If cls07Parameter.Parameter_Retrieve("IAF-ACTIVATE") <> "Y" Then
            If sFld = "" Then
                Return ""
                Exit Function
            End If
        End If
        Try

            If cls07Parameter.Parameter_Retrieve("IAF-ACTIVATE") = "Y" Then

                Dim tempds As DataSet = cls00Connection.getDataSet("SELECT * FROM m01GoGLDesc WHERE Module='" & vModule & "' ", vpConnStr)

                If tempds.Tables(0).Rows.Count > 0 Then
                    sFld = tempds.Tables(0).Rows(0)!GlDesc.ToString
                End If

                If vModule = "RECV" Or vModule = "PAYV" Then
                    Get_GoGLDesc = ""
                    Exit Function
                Else
                    sSQL = "SELECT " & sFld & " AS GlDesc FROM " & sTblDetail &
                       " WHERE VoucherNumber='" & vVoucherNo & "'"

                    ds = cls00Connection.getDataSet(sSQL, vpConnStr)

                    If ds.Tables(0).Rows.Count > 0 Then
                        sDesc = ds.Tables(0).Rows(0)!GlDesc.ToString
                    End If
                End If

            ElseIf UCase$(vModule) = UCase$(vSubCode) Or vSubCode Like "GST*" Then  ' retrieve from same table
                sSQL = "SELECT " & sFld & " AS GlDesc FROM " & sTblHeader &
                        " WHERE VoucherNumber='" & vVoucherNo & "'"
                ds = cls00Connection.getDataSet(sSQL, vpConnStr)

                If ds.Tables(0).Rows.Count > 0 Then
                    sDesc = ds.Tables(0).Rows(0)!GlDesc.ToString
                End If
            Else
                sSQL = "SELECT " & sFld & " AS GlDesc FROM " & sTblHeader & "," & sTblDetail &
                        " WHERE " & sTblHeader & ".VoucherNumber=" & sTblDetail & ".VoucherNumber" &
                        " AND " & sTblDetail & ".Code=" & vCodeDetail
                ds = cls00Connection.getDataSet(sSQL, vpConnStr)

                If ds.Tables(0).Rows.Count > 0 Then
                    sDesc = ds.Tables(0).Rows(0)!GlDesc.ToString
                End If
            End If
        Catch ex As Exception
            Throw ex
        End Try

        Get_GoGLDesc = sDesc

        ds.Clear()
        ds.Dispose()
    End Function

    ' Load in settings from m01GoGLDesc based on module, and init public variable for GoGL Description
    Public Sub Init_GoGLDesc(Optional ByVal pModule As String = "*")
        Dim ds As New DataSet
        Dim strSqlFront As String = "SELECT * FROM m01GoGLDesc WHERE "

        Try
            Select Case UCase$(pModule)
                Case "*"  'Init all variable
                Case "JRNV" 'Journal voucher
                    ds = cls00Connection.getDataSet(strSqlFront & " Module='JRNV' AND SubCode='JRNV'", vpConnStr)
                    If ds.Tables(0).Rows.Count > 0 Then vppJrnvGoGLJrnv = ds.Tables(0).Rows(0)!GlDesc.ToString

                    ds = cls00Connection.getDataSet(strSqlFront & " Module='JRNV' AND SubCode='DIST'", vpConnStr)
                    If ds.Tables(0).Rows.Count > 0 Then vppJrnvGoGLDist = ds.Tables(0).Rows(0)!GlDesc.ToString

                    ds = cls00Connection.getDataSet(strSqlFront & " Module='JRNV' AND SubCode='APIN'", vpConnStr)
                    If ds.Tables(0).Rows.Count > 0 Then vppJrnvGOGLApin = ds.Tables(0).Rows(0)!GlDesc.ToString

                    ds = cls00Connection.getDataSet(strSqlFront & " Module='JRNV' AND SubCode='APLD'", vpConnStr)
                    If ds.Tables(0).Rows.Count > 0 Then vppJrnvGoGLApld = ds.Tables(0).Rows(0)!GlDesc.ToString

                    ds = cls00Connection.getDataSet(strSqlFront & " Module='JRNV' AND SubCode='GSTI'", vpConnStr)
                    If ds.Tables(0).Rows.Count > 0 Then vppJrnvGoGLGsti = ds.Tables(0).Rows(0)!GlDesc.ToString

                Case "PAYV"
                    ds = cls00Connection.getDataSet(strSqlFront & " Module='PAYV' AND SubCode='PAYV'", vpConnStr)
                    If ds.Tables(0).Rows.Count > 0 Then vppPayvGoGLPayv = ds.Tables(0).Rows(0)!GlDesc.ToString

                    ds = cls00Connection.getDataSet(strSqlFront & " Module='PAYV' AND SubCode='DIST'", vpConnStr)
                    If ds.Tables(0).Rows.Count > 0 Then vppPayvGoGLDist = ds.Tables(0).Rows(0)!GlDesc.ToString

                    ds = cls00Connection.getDataSet(strSqlFront & " Module='PAYV' AND SubCode='APIN'", vpConnStr)
                    If ds.Tables(0).Rows.Count > 0 Then vppPayvGOGLApin = ds.Tables(0).Rows(0)!GlDesc.ToString

                    ds = cls00Connection.getDataSet(strSqlFront & "Module='PAYV' AND SubCode='APLD'", vpConnStr)
                    If ds.Tables(0).Rows.Count > 0 Then vppPAYVGoGLApld = ds.Tables(0).Rows(0)!GlDesc.ToString

                    ds = cls00Connection.getDataSet(strSqlFront & " Module='PAYV' AND SubCode='GSTI'", vpConnStr)
                    If ds.Tables(0).Rows.Count > 0 Then vppPayvGoGLGsti = ds.Tables(0).Rows(0)!GlDesc.ToString

                    ds = cls00Connection.getDataSet(strSqlFront & " Module='PAYV' AND SubCode='VEPU'", vpConnStr)
                    If ds.Tables(0).Rows.Count > 0 Then vppPayvGoGLVepu = ds.Tables(0).Rows(0)!GlDesc.ToString

                    ds = cls00Connection.getDataSet(strSqlFront & " Module='PAYV' AND SubCode='VESL'", vpConnStr)
                    If ds.Tables(0).Rows.Count > 0 Then vppPayvGoGLVesl = ds.Tables(0).Rows(0)!GlDesc.ToString

                    ds = cls00Connection.getDataSet(strSqlFront & " Module='PAYV' AND SubCode='VECM'", vpConnStr)
                    If ds.Tables(0).Rows.Count > 0 Then vppPayvGoGLVecm = ds.Tables(0).Rows(0)!GlDesc.ToString

                    ds = cls00Connection.getDataSet(strSqlFront & " Module='PAYV' AND SubCode='VEST'", vpConnStr)
                    If ds.Tables(0).Rows.Count > 0 Then vppPayvGoGLVest = ds.Tables(0).Rows(0)!GlDesc.ToString
                Case "RECV"
                    ds = cls00Connection.getDataSet(strSqlFront & " Module='RECV' AND SubCode='RECV'", vpConnStr)
                    If ds.Tables(0).Rows.Count > 0 Then vppRecvGoGLRecv = ds.Tables(0).Rows(0)!GlDesc.ToString

                    ds = cls00Connection.getDataSet(strSqlFront & " Module='RECV' AND SubCode='DIST'", vpConnStr)
                    If ds.Tables(0).Rows.Count > 0 Then vppRecvGoGLDist = ds.Tables(0).Rows(0)!GlDesc.ToString

                    ds = cls00Connection.getDataSet(strSqlFront & " Module='RECV' AND SubCode='ARIN'", vpConnStr)
                    If ds.Tables(0).Rows.Count > 0 Then vppRecvGoGLArin = ds.Tables(0).Rows(0)!GlDesc.ToString

                    ds = cls00Connection.getDataSet(strSqlFront & " Module='RECV' AND SubCode='ARLD'", vpConnStr)
                    If ds.Tables(0).Rows.Count > 0 Then vppRecvGoGLArld = ds.Tables(0).Rows(0)!GlDesc.ToString

                    ds = cls00Connection.getDataSet(strSqlFront & " Module='RECV' AND SubCode='GSTO'", vpConnStr)
                    If ds.Tables(0).Rows.Count > 0 Then vppRecvGoGLGsto = ds.Tables(0).Rows(0)!GlDesc.ToString

                    ds = cls00Connection.getDataSet(strSqlFront & " Module='RECV' AND SubCode='VEPU'", vpConnStr)
                    If ds.Tables(0).Rows.Count > 0 Then vppRecvGoGLVepu = ds.Tables(0).Rows(0)!GlDesc.ToString

                    ds = cls00Connection.getDataSet(strSqlFront & " Module='RECV' AND SubCode='VESL'", vpConnStr)
                    If ds.Tables(0).Rows.Count > 0 Then vppRecvGoGLVesl = ds.Tables(0).Rows(0)!GlDesc.ToString

                    ds = cls00Connection.getDataSet(strSqlFront & " Module='RECV' AND SubCode='VECM'", vpConnStr)
                    If ds.Tables(0).Rows.Count > 0 Then vppRecvGoGLVecm = ds.Tables(0).Rows(0)!GlDesc.ToString

                    ds = cls00Connection.getDataSet(strSqlFront & " Module='RECV' AND SubCode='VEST'", vpConnStr)
                    If ds.Tables(0).Rows.Count > 0 Then vppRecvGoGLVest = ds.Tables(0).Rows(0)!GlDesc.ToString
                Case "ARIN"
                    ds = cls00Connection.getDataSet(strSqlFront & "Module='ARIN' AND SubCode='ARIN'", vpConnStr)
                    If ds.Tables(0).Rows.Count > 0 Then vppArinGoGLArin = ds.Tables(0).Rows(0)!GlDesc.ToString

                    ds = cls00Connection.getDataSet(strSqlFront & " Module='ARIN' AND SubCode='DIST'", vpConnStr)
                    If ds.Tables(0).Rows.Count > 0 Then vppArinGoGLDist = ds.Tables(0).Rows(0)!GlDesc.ToString

                    ds = cls00Connection.getDataSet(strSqlFront & " Module='ARIN' AND SubCode='STCK'", vpConnStr)
                    If ds.Tables(0).Rows.Count > 0 Then vppArinGoGLDist = ds.Tables(0).Rows(0)!GlDesc.ToString

                    ds = cls00Connection.getDataSet(strSqlFront & " Module='ARIN' AND SubCode='GSTO'", vpConnStr)
                    If ds.Tables(0).Rows.Count > 0 Then vppArinGoGLGsto = ds.Tables(0).Rows(0)!GlDesc.ToString

                Case "APIN"
                    ds = cls00Connection.getDataSet(strSqlFront & " Module='APIN' AND SubCode='APIN'", vpConnStr)
                    If ds.Tables(0).Rows.Count > 0 Then vppApinGoGLApin = ds.Tables(0).Rows(0)!GlDesc.ToString

                    ds = cls00Connection.getDataSet(strSqlFront & " Module='APIN' AND SubCode='DIST'", vpConnStr)
                    If ds.Tables(0).Rows.Count > 0 Then vppApinGoGLDist = ds.Tables(0).Rows(0)!GlDesc.ToString

                    ds = cls00Connection.getDataSet(strSqlFront & " Module='APIN' AND SubCode='GRNT'", vpConnStr)
                    If ds.Tables(0).Rows.Count > 0 Then vppApinGoGLGrnt = ds.Tables(0).Rows(0)!GlDesc.ToString

                    ds = cls00Connection.getDataSet(strSqlFront & " Module='APIN' AND SubCode='GSTI'", vpConnStr)
                    If ds.Tables(0).Rows.Count > 0 Then vppApinGoGLGsti = ds.Tables(0).Rows(0)!GlDesc.ToString
            End Select

            ds.Clear()
            ds.Dispose()
        Catch ex As Exception
            MsgBox("<z02GL.Init_GoGLDesc> " & ex.Message)
        End Try
    End Sub
    Sub GlTrans_Add(ByVal vTYPE As String, ByVal vTransDate As Date, ByVal vCalendarPeriod As String, ByVal vGlPeriod As String, ByVal vLedgerCode As String,
                    ByVal vSub As String, ByVal vSubDist As String, ByVal vTransReference As String, ByVal vTransactionID As String, ByVal vTransSubReference As String,
                    ByVal vTransReferenceDate As Date, ByVal vCurrency As String, ByVal vDescription As String, ByRef vAction As String, ByVal vOriginal As Double,
                    ByVal vBase As Double, ByVal vSubLedgerCode As String, ByVal vCostCode As String, ByVal vItemCode As String, ByVal vSubType As String,
                    ByVal vContactType As String, ByVal vCustCode As String, ByVal vGroupID As String, ByVal vDetailID As String, ByVal vGrpLedgerDesc As String,
                    ByVal vSubRef As String, ByVal vRefTableName As String, ByVal vRefTableCode As Integer, ByVal vInternalBranch As String)


        Try
            Dim vRsStr As String

            Dim dsFieldLength As New DataSet
            dsFieldLength = pGetTableFields("m02GlTransaction", vpConnStr)

            If vOriginal = 0 And vBase = 0 Then
                Exit Sub
            End If

            If vAction = "O" Then
                vAction = "R"
            End If

            vRsStr = "INSERT INTO m02GlTransaction (
                      TransDate, CalendarPeriod, GlPeriod, LedgerCode,  SubLedgerCode,  Sub,  SubDist,  TransReference,  TransactionID,  TransSubReference,  
                      TransReferenceDate,  CostCode,  ItemCode,  Currency,  Description,  Action,  DebitOriginal,  DebitBase,  CreditOriginal,  CreditBase,  
                      SubType,  CostType,  ContactType,  CustCode,  GroupID,  DetailID,  GrpLedgerDesc,  SubReference,  RefTableName,  RefTableCode , 
                      InternalBranch)
                      VALUES 
                      (   Convert( DateTime,'" & vTransDate & "',103 ), '" & vCalendarPeriod & "', '" & vGlPeriod & "', '" & vLedgerCode & "', 
                         '" & vSubLedgerCode & "', '" & vSub & "', '" & vSubDist & "', 
                         '" & cls00Regional.String_Filter(Strings.Left(vTransReference, pGetFieldLength(dsFieldLength, "TransReference"))) & "', 
                         '" & cls00Regional.String_Filter(Strings.Left(vTransactionID, pGetFieldLength(dsFieldLength, "TransactionID"))) & "', 
                         '" & cls00Regional.String_Filter(Strings.Left(vTransSubReference, pGetFieldLength(dsFieldLength, "TransSubReference"))) & "', 
                         Convert(DateTime,'" & vTransReferenceDate & "',103), 
                         '" & cls00Regional.String_Filter(Strings.Left(vCostCode, pGetFieldLength(dsFieldLength, "CostCode"))) & "', 
                         '" & cls00Regional.String_Filter(Strings.Left(vItemCode, pGetFieldLength(dsFieldLength, "ItemCode"))) & "', 
                         '" & vCurrency & "', 
                         N'" & cls00Regional.String_Filter(Strings.Left(vDescription, pGetFieldLength(dsFieldLength, "Description"))) & "', 
                         '" & cls00Regional.String_Filter(vAction) & "', "

            If vTYPE = "D" Then
                If vAction = "G" Then
                    vRsStr = vRsStr & "" & vOriginal & ", " & vBase & ",0,0, "
                Else
                    vRsStr = vRsStr & "0,0," & vOriginal & "," & vBase & ", "
                End If
            Else
                If vAction = "G" Then
                    vRsStr = vRsStr & "0,0," & vOriginal & "," & vBase & ", "
                Else
                    vRsStr = vRsStr & "" & vOriginal & "," & vBase & ",0,0, "
                End If
            End If

            ' (GrpDetName) value
            vRsStr = vRsStr &
                     "'" & cls00Regional.String_Filter(vSubType) & "', " &
                     "'', " &
                     "'" & cls00Regional.String_Filter(vContactType) & "', " &
                     "'" & cls00Regional.String_Filter(vCustCode) & "', " &
                     "'" & cls00Regional.String_Filter(vGroupID) & "', " &
                     "'" & cls00Regional.String_Filter(vDetailID) & "', " &
                     "'" & cls00Regional.String_Filter(Strings.Left(vGrpLedgerDesc, pGetFieldLength(dsFieldLength, "GrpLedgerDesc"))) & "', " &
                     "'" & cls00Regional.String_Filter(vSubRef) & "', " &
                     "'" & cls00Regional.String_Filter(vRefTableName) & "', " &
                     "" & Val(vRefTableCode) & " , " &
                     " '" & vInternalBranch & "') "

            If cls00Connection.UpdateData(vRsStr, vpConnStr) = False Then
                Throw New Exception("Insert Error")
            End If

            If vAction = "O" Or vAction = "R" Then
                vBase = -vBase
                vOriginal = -vOriginal
            End If


            dsFieldLength.Clear()
            dsFieldLength.Dispose()
        Catch ex As Exception

        End Try
    End Sub


    'Sub GlTrans_Add(ByVal vTYPE As String, ByVal vTransDate As Date, ByVal vCalendarPeriod As String,
    ' ByVal vGlPeriod As String, ByVal vLedgerCode As String, ByVal vSub As String, ByVal vSubDist As String,
    ' ByVal vTransReference As String, ByVal vTransactionID As String, ByVal vTransSubReference As String, ByVal vTransReferenceDate As Date,
    ' ByVal vCurrency As String, ByVal vDescription As String, ByRef vAction As String, ByVal vOriginal As Double,
    ' ByVal vBase As Double, Optional ByVal vSubLedgerCode As String = "", Optional ByVal vCostCode As String = "",
    ' Optional ByVal vItemCode As String = "", Optional ByVal vSubType As String = "",
    ' Optional ByVal vContactType As String = "", Optional ByVal vCustCode As String = "",
    ' Optional ByVal vGroupID As String = "", Optional ByVal vDetailID As String = "", Optional ByVal vGrpLedgerDesc As String = "", Optional ByVal vSubRef As String = "",
    ' Optional ByVal vRefTableName As String = "", Optional ByVal vRefTableCode As Integer = 0)

    '    Dim vRsStr As String

    '    Dim dsFieldLength As New DataSet
    '    dsFieldLength = pGetTableFields("m02GlTransaction", vpConnStr)


    '    If vOriginal = 0 And vBase = 0 Then
    '        Exit Sub
    '    End If

    '    If vAction = "O" Then
    '        vAction = "R"
    '    End If

    '    vRsStr = "INSERT INTO m02GlTransaction (" &
    '             "TransDate, " &
    '             "CalendarPeriod, " &
    '             "GlPeriod, " &
    '             "LedgerCode, " &
    '             "SubLedgerCode, " &
    '             "Sub, " &
    '             "SubDist, " &
    '             "TransReference, " &
    '             "TransactionID, " &
    '             "TransSubReference, " &
    '             "TransReferenceDate, " &
    '             "CostCode, " &
    '             "ItemCode, " &
    '             "Currency, " &
    '             "Description, " &
    '             "Action, " &
    '             "DebitOriginal, " &
    '             "DebitBase, " &
    '             "CreditOriginal, " &
    '             "CreditBase, " &
    '             "SubType, " &
    '             "CostType, " &
    '             "ContactType, " &
    '             "CustCode, " &
    '             "GroupID, " &
    '             "DetailID, " &
    '             "GrpLedgerDesc, " &
    '             "SubReference, " &
    '             "RefTableName, " &
    '             "RefTableCode) VALUES "
    '    vRsStr = vRsStr &
    '             "(Convert(DateTime,'" & vTransDate & "',103), " &
    '             "'" & vCalendarPeriod & "', " &
    '             "'" & vGlPeriod & "', " &
    '             "'" & vLedgerCode & "', " &
    '             "'" & vSubLedgerCode & "', " &
    '             "'" & vSub & "', " &
    '             "'" & vSubDist & "', " &
    '             "'" & cls00Regional.String_Filter(Strings.Left(vTransReference, pGetFieldLength(dsFieldLength, "TransReference"))) & "', " &
    '             "'" & cls00Regional.String_Filter(Strings.Left(vTransactionID, pGetFieldLength(dsFieldLength, "TransactionID"))) & "', " &
    '             "'" & cls00Regional.String_Filter(Strings.Left(vTransSubReference, pGetFieldLength(dsFieldLength, "TransSubReference"))) & "', " &
    '             "CONVERT(DateTime,'" & vTransReferenceDate & "',103), " &
    '             "'" & cls00Regional.String_Filter(Strings.Left(vCostCode, pGetFieldLength(dsFieldLength, "CostCode"))) & "', " &
    '             "'" & cls00Regional.String_Filter(Strings.Left(vItemCode, pGetFieldLength(dsFieldLength, "ItemCode"))) & "', " &
    '             "'" & vCurrency & "', " &
    '             "N'" & cls00Regional.String_Filter(Strings.Left(vDescription, pGetFieldLength(dsFieldLength, "Description"))) & "', " &
    '             "'" & cls00Regional.String_Filter(vAction) & "', "

    '    If vTYPE = "D" Then
    '        If vAction = "G" Then
    '            vRsStr = vRsStr & "" & vOriginal & ", " & vBase & ",0,0, "
    '        Else
    '            vRsStr = vRsStr & "0,0," & vOriginal & "," & vBase & ", "
    '        End If
    '    Else
    '        If vAction = "G" Then
    '            vRsStr = vRsStr & "0,0," & vOriginal & "," & vBase & ", "
    '        Else
    '            vRsStr = vRsStr & "" & vOriginal & "," & vBase & ",0,0, "
    '        End If
    '    End If

    '    ' (GrpDetName) value
    '    vRsStr = vRsStr &
    '             "'" & cls00Regional.String_Filter(vSubType) & "', " &
    '             "'', " &
    '             "'" & cls00Regional.String_Filter(vContactType) & "', " &
    '             "'" & cls00Regional.String_Filter(vCustCode) & "', " &
    '             "'" & cls00Regional.String_Filter(vGroupID) & "', " &
    '             "'" & cls00Regional.String_Filter(vDetailID) & "', " &
    '             "'" & cls00Regional.String_Filter(Strings.Left(vGrpLedgerDesc, pGetFieldLength(dsFieldLength, "GrpLedgerDesc"))) & "', " &
    '             "'" & cls00Regional.String_Filter(vSubRef) & "', " &
    '             "'" & cls00Regional.String_Filter(vRefTableName) & "', " &
    '             "" & Val(vRefTableCode) & ") "

    '    If cls00Connection.UpdateData(vRsStr, vpConnStr) = False Then
    '        Throw New Exception("Insert Error")
    '    End If

    '    dsFieldLength.Clear()
    '    dsFieldLength.Dispose()
    'End Sub

    Public Function Document_CustName(ByVal pModCode As String, ByVal pVoucherNumber As String) As String
        Document_CustName = ""
        Dim dsTemp As DataSet
        Dim strSql As String
        Document_CustName = ""
        strSql = ""
        Select Case pModCode
            Case "APIN"
                strSql = "SELECT CustName A       FROM m02Payable WHERE VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "' "
            Case "ARIN"
                strSql = "SELECT CustName A       FROM m02Sales   WHERE VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "' "
            Case "RECV"
                strSql = "SELECT ReceiptFromAcc A FROM m02Recv    WHERE VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "' "
            Case "PAYV"
                strSql = "SELECT PaymentToAcc A   FROM m02Payv    WHERE VoucherNumber='" & cls00Regional.String_Filter(pVoucherNumber) & "' "
            Case "JRNV"
                strSql = ""
        End Select

        If strSql <> "" Then
            dsTemp = cls00Connection.getDataSet(strSql, vpConnStr)
            If dsTemp.Tables(0).Rows.Count > 0 Then
                Document_CustName = Trim$(GetDsValue(dsTemp, "a"))
            End If
        End If
    End Function

    Function LedgerCode_Exist(ByVal vLedgerCode As String, Optional ByVal vSubLedgerCode As String = "",
                           Optional ByVal vCheckSubLedger As Boolean = False) As Boolean
        LedgerCode_Exist = False

        Dim str As String

        Try
            ' optional parameter for checking of sub ledger code
            If vSubLedgerCode = "" And vCheckSubLedger = False Then
                str = "SELECT LedgerCode, LedgerName,Gst FROM m02ChartOfAccounts WHERE LedgerCode = '" & cls00Regional.String_Filter(vLedgerCode) & "'"
            Else
                str = "SELECT LedgerCode, LedgerName, Gst FROM m02ChartOfAccounts " _
                    & "WHERE LedgerCode = '" & cls00Regional.String_Filter(vLedgerCode) & "' " _
                    & "AND SubLedgerCode = '" & cls00Regional.String_Filter(vSubLedgerCode) & "'"
            End If

            Dim conn As New SqlConnection(vpConnStr)
            Dim dr As SqlDataReader = cls00Connection.getDataReader(str, conn)

            If dr Is Nothing Then
                LedgerCode_Exist = False
            Else
                LedgerCode_Exist = True
                dr.Close()
            End If

            conn.Close()
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Function LedgerCode_Gst(ByVal pLedgerCode As String, Optional ByVal pSubLedgerCode As String = "",
      Optional ByVal pCheckSubLedger As Boolean = False) As String
        LedgerCode_Gst = ""

        Dim vpDs02ChartSel As New DataSet

        Try
            ' optional parameter for checking of sub ledger code
            If pLedgerCode = "" And pCheckSubLedger = False Then
                vpDs02ChartSel = cls00Connection.getDataSet("SELECT LedgerCode, LedgerName,Gst FROM m02ChartOfAccounts WHERE LedgerCode = '" & cls00Regional.String_Filter(pLedgerCode) & "'", vpConnStr)
            Else
                vpDs02ChartSel = cls00Connection.getDataSet("SELECT LedgerCode, LedgerName,Gst FROM m02ChartOfAccounts WHERE LedgerCode = '" & cls00Regional.String_Filter(pLedgerCode) & "' AND SubLedgerCode = '" & cls00Regional.String_Filter(pSubLedgerCode) & "'", vpConnStr)
            End If

            If vpDs02ChartSel.Tables(0).Rows.Count <= 0 Then
                LedgerCode_Gst = ""
            Else
                LedgerCode_Gst = vpDs02ChartSel.Tables(0).Rows(0)!gst.ToString
            End If
        Catch ex As Exception
            MsgBox("<z02GL.LedgerCode_Gst> " & ex.Message)
        Finally
            vpDs02ChartSel.Clear()
            vpDs02ChartSel.Dispose()
        End Try
    End Function

    Public Function RecalculateDoc(ByVal vDocumentNo As String, ByVal vModCode As String) As Boolean
        Dim pSql As String
        Dim sDebitBase As Double
        Dim sDebitOriginal As Double
        Dim sPaidBase As Double
        Dim sPaidOriginal As Double
        Dim sCreditBase As Double
        Dim sCreditOriginal As Double
        Dim sReceiptBase As Double
        Dim sReceiptOriginal As Double
        Dim sExchangePL As Double

        Dim pDsJRNV As New DataSet
        Dim pDsRECV As New DataSet
        Dim pDsMOD As New DataSet

        RecalculateDoc = False

        Try


            Select Case vModCode
                Case "APIN"
                    'From Journal
                    pSql = "Select Sum(m02JRNVdet.DebitBase - m02JRNVdet.CreditBase) as sDebitBase, " &
                        "Sum(m02JRNVdet.DebitOriginal - m02JRNVdet.CreditOriginal) as sDebitOriginal from m02JRNVdet, m02JRNV " &
                        "where m02JRNVdet.Sub = 'APIN' and m02JRNV.PostStatus = 'P' and m02JRNVdet.VoucherNumber = m02JRNV.VoucherNumber and " &
                        "m02JRNVdet.RefType = '" & vDocumentNo & "'"

                    With pDsJRNV
                        pDsJRNV = cls00Connection.getDataSet(pSql, vpConnStr)

                        If pDsJRNV.Tables(0).Rows.Count <= 0 Then
                            sDebitBase = 0
                            sDebitOriginal = 0
                        Else
                            sDebitBase = Val(pDsJRNV.Tables(0).Rows(0)!sDebitBase.ToString)
                            sDebitOriginal = Val(pDsJRNV.Tables(0).Rows(0)!sDebitOriginal.ToString)
                        End If
                    End With

                    'From Receipt
                    pSql = "Select Sum(m02PAYVdet.ValueBase) as sPaidBase, Sum(m02PAYVdet.ValueOriginal) as sPaidOriginal, " &
                            "Sum(m02PAYVdet.ExchangePL) as sExchangePL from m02PAYVdet, m02PAYV " &
                            "where m02PAYVdet.SubCode = 'APIN' and m02PAYV.PostStatus = 'P' and m02PAYVdet.VoucherNumber = m02PAYV.VoucherNumber and " &
                            "m02PAYVdet.refType = '" & vDocumentNo & "'"

                    With pDsRECV
                        pDsRECV = cls00Connection.getDataSet(pSql, vpConnStr)

                        If pDsRECV.Tables(0).Rows.Count <= 0 Then
                            sPaidBase = 0
                            sPaidOriginal = 0
                            sExchangePL = 0
                        Else
                            sPaidBase = Val(pDsRECV.Tables(0).Rows(0)!sPaidBase.ToString)
                            sPaidOriginal = Val(pDsRECV.Tables(0).Rows(0)!sPaidOriginal.ToString)
                            sExchangePL = Val(pDsRECV.Tables(0).Rows(0)!sExchangePL.ToString)
                        End If
                    End With

                    'Update Payable invoices
                    pSql = "Update m02Payable set WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', Debitbase = " & sDebitBase & ", DebitOriginal = " & sDebitOriginal & ", " &
                            "PaymentBase = " & sPaidBase & ", PaymentOriginal = " & sPaidOriginal & ", exchangePL = " & sExchangePL & " " &
                            "Where VoucherNumber = '" & vDocumentNo & "'"

                    With pDsMOD
                        If cls00Connection.UpdateData(pSql, vpConnStr) = False Then
                            MsgBox("update error!")
                        End If
                    End With

                Case "ARIN"
                    'APIN - Jrnv
                    pSql = "Select Sum(m02JRNVdet.CreditBase - m02JRNVdet.DebitBase) as sCreditBase, " &
                        "Sum(m02JRNVdet.CreditOriginal - m02JRNVdet.DebitOriginal) as sCreditOriginal from m02JRNVdet, m02JRNV " &
                        "where m02JRNVdet.Sub = 'ARIN' and m02JRNV.PostStatus = 'P' and m02JRNVdet.VoucherNumber = m02JRNV.VoucherNumber and " &
                        "m02JRNVdet.RefType = '" & vDocumentNo & "'"

                    With pDsJRNV
                        pDsJRNV = cls00Connection.getDataSet(pSql, vpConnStr)

                        If pDsJRNV.Tables(0).Rows.Count <= 0 Then
                            sCreditBase = 0
                            sCreditOriginal = 0
                        Else
                            sCreditBase = Val(pDsJRNV.Tables(0).Rows(0)!sCreditBase.ToString)
                            sCreditOriginal = Val(pDsJRNV.Tables(0).Rows(0)!sCreditOriginal.ToString)
                        End If
                    End With

                    'APIN - Recv
                    pSql = "Select Sum(m02RECVdet.ValueBase) as sReceiptBase, Sum(m02RECVdet.ValueOriginal) as sReceiptOriginal, " &
                            "Sum(m02RECVdet.ExchangePL) as sExchangePL from m02RECVdet, m02RECV " &
                            "where m02RECVdet.SubCode = 'ARIN' and m02RECV.PostStatus = 'P' and m02RECVdet.VoucherNumber = m02RECV.VoucherNumber and " &
                            "m02RECVdet.RefType = '" & vDocumentNo & "'"

                    With pDsRECV
                        pDsRECV = cls00Connection.getDataSet(pSql, vpConnStr)

                        If pDsRECV.Tables(0).Rows.Count <= 0 Then
                            sReceiptBase = 0
                            sReceiptOriginal = 0
                            sExchangePL = 0
                        Else
                            sReceiptBase = Val(pDsRECV.Tables(0).Rows(0)!sReceiptBase.ToString)
                            sReceiptOriginal = Val(pDsRECV.Tables(0).Rows(0)!sReceiptOriginal.ToString)
                            sExchangePL = Val(pDsRECV.Tables(0).Rows(0)!sExchangePL.ToString)
                        End If
                    End With

                    'Update Sales or Receipt
                    pSql = "Update m02Sales set WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(Windows.Forms.SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(Windows.Forms.SystemInformation.ComputerName, 25)) & "', CreditBase = " & sCreditBase & ", CreditOriginal = " & sCreditOriginal & ", " &
                            "ReceiptBase = " & sReceiptBase & ", ReceiptOriginal = " & sReceiptOriginal & ", exchangePL = " & sExchangePL & " " &
                            "Where VoucherNumber = '" & vDocumentNo & "'"

                    With pDsMOD
                        If cls00Connection.UpdateData(pSql, vpConnStr) = False Then
                            MsgBox("update error!")
                        End If
                    End With
            End Select

            Call UpdateHeader(vDocumentNo, vModCode)
            RecalculateDoc = True
        Catch ex As Exception
            MsgBox("<z02GL.RecalculateDoc> " & ex.Message)
        End Try
        pDsJRNV.Clear() : pDsJRNV.Dispose()
        pDsRECV.Clear() : pDsRECV.Dispose()
        pDsMOD.Clear() : pDsMOD.Dispose()
    End Function
    'finish
    Public Sub GlTrans_GRN(ByVal pGrNote As String, ByVal pModCode As String, ByVal pType As String)
        Try
            Dim LSsql As String, LRs14GRN As New DataSet, LRs14GRNDet As New DataSet,
                LSGlDesc As String, LSWIPType As String, LNHeaderAmtOrg As Double, LNHeaderAmt As Double,
                LNDetailAmtOrg As Double, LNDetailAmt As Double

            '''' HEADER ''''
            LSsql = "SELECT * FROM m14GRN WHERE GrNote = '" & cls00Regional.String_Filter(pGrNote) & "' "
            LRs14GRN = cls00Connection.getDataSet(LSsql)

            If RowCount(LRs14GRN) > 0 Then
                LNHeaderAmt = GetDsValue(LRs14GRN, "GrValue")
                LNHeaderAmtOrg = GetDsValue(LRs14GRN, "oGRValue")
                LSGlDesc = GetDsValue(LRs14GRN, "CCode") & " " & GetDsValue(LRs14GRN, "CName") & " : " & GetDsValue(LRs14GRN, "Remark") & ""

                If pType = "G" Then
                    LNHeaderAmt = -LNHeaderAmt
                    LNHeaderAmtOrg = -LNHeaderAmtOrg
                End If
                'Update Chart Of Accounts for GRN Header's Ledger Code + Sub Ledger Code
                Call Coa_Update(GetDsValue(LRs14GRN, "LedgerCode"), GetDsValue(LRs14GRN, "GlPeriod"), LNHeaderAmt, LNHeaderAmtOrg,
                                GetDsValue(LRs14GRN, "SubLedgerCode"), "")
            End If

            '''' DETAIL ''''
            LSsql = "SELECT * FROM m14GRNDet WHERE GrNote = '" & cls00Regional.String_Filter(pGrNote) & "' "
            LRs14GRNDet = cls00Connection.getDataSet(LSsql)

            If RowCount(LRs14GRNDet) > 0 Then
                For i = 0 To RowCount(LRs14GRNDet) - 1
                    LNDetailAmt = GetDsValue(LRs14GRNDet, "Value", i)
                    LNDetailAmtOrg = GetDsValue(LRs14GRNDet, "OValue", i)
                    LSGlDesc = GetDsValue(LRs14GRN, "CName") & " " & GetDsValue(LRs14GRNDet, "Descrip1", i)

                    Call GlTrans_Add("D", GetDsValue(LRs14GRN, "GrDate"), GetDsValue(LRs14GRN, "ClPeriod"),
                         GetDsValue(LRs14GRN, "GlPeriod"), GetDsValue(LRs14GRNDet, "LedgerCode", i), pModCode, GetDsValue(LRs14GRNDet, "subcode", i), pModCode, GetDsValue(LRs14GRN, "grnote"), "GRNT-" & GetDsValue(LRs14GRN, "code"),
                         GetDsValue(LRs14GRNDet, "stockid", i), GetDsValue(LRs14GRN, "GrDate"), "S$", LSGlDesc, pType, GetDsValue(LRs14GRNDet, "OValue", i),
                         Val(GetDsValue(LRs14GRNDet, "Value", i)), GetDsValue(LRs14GRNDet, "SubLedgerCode", i), GetDsValue(LRs14GRNDet, "Location", i), GetDsValue(LRs14GRNDet, "stkloca", i), GetDsValue(LRs14GRNDet, "SubType", i),
                         GetDsValue(LRs14GRN, "CType"), GetDsValue(LRs14GRN, "CCode"), "", "", "", "", "", "")

                    If pType = "R" Then
                        LNDetailAmt = -LNDetailAmt
                        LNDetailAmtOrg = -LNDetailAmtOrg
                    End If

                    'Update Chart Of Accounts for the GRN Detail's LedgerCode + Sub Ledger Code
                    Call Coa_Update(GetDsValue(LRs14GRNDet, "LedgerCode", i), GetDsValue(LRs14GRN, "GlPeriod", i),
                                    LNDetailAmt, LNDetailAmtOrg, GetDsValue(LRs14GRNDet, "SubLedgerCode", i), "")

                    'Update Project WIP when SubCode is PROJ
                    If GetDsValue(LRs14GRNDet, "subcode", i) = "PROJ" Then
                        LSWIPType = cls12Project.m12Project_WIPType(GetDsValue(LRs14GRNDet, "SubType", i), "WIP")
                        Call cls12Project.m12Project_UpdateWIP(GetDsValue(LRs14GRNDet, "stockid", i), GetDsValue(LRs14GRN, "GlPeriod"), LSWIPType,
                                                               LNDetailAmt)
                    End If
                Next i
            End If

            'Update GL Status in Header
            With LRs14GRN
                If pType = "G" Then
                    cls00Connection.UpdateData("update m14grn set GlStatus='G' where code=" & GetDsValue(LRs14GRN, "code"))
                Else
                    cls00Connection.UpdateData("update m14grn set GlStatus='O' where code=" & GetDsValue(LRs14GRN, "code"))
                End If
            End With

            LRs14GRN.Clear()
            LRs14GRN.Dispose()
            LRs14GRNDet.Clear()
            LRs14GRNDet.Dispose()
        Catch ex As Exception
            MsgBox("<z02GL.GlTrans_GRN> " & ex.Message)
        End Try
    End Sub

#Region "COA RELATED"

    Public Sub Coa_Update(ByVal vLedgerCode As String, ByVal vPeriod As String, ByVal vBaseAmount As Double, ByVal vOriginalAmount As Double,
                          ByVal vSubLedgerCode As String, ByVal vInternalBranch As String)
        Dim vRsStr As String

        ' Base Amount
        vRsStr = " UPDATE m02ChartOfAccounts SET "
        vRsStr = vRsStr & "CurrentPeriod" & Right(vPeriod, 2) & " =isnull(CurrentPeriod" & Right(vPeriod, 2) & ",0) +"


        vRsStr = vRsStr & vBaseAmount & " WHERE LedgerCode = '" & vLedgerCode & "' " &
                    "AND SubLedgerCode = '" & vSubLedgerCode & "' AND isNull( InternalBranch , '') = '" & vInternalBranch & "'"
        If cls00Connection.UpdateData(vRsStr, vpConnStr) = False Then
            Throw New Exception("coa update error!")
        End If

        ' Original Amount
        vRsStr = "UPDATE m02ChartOfAccounts SET "
        vRsStr = vRsStr & "OrgCurrentPeriod" & Right(vPeriod, 2) & " = isnull(OrgCurrentPeriod" & Right(vPeriod, 2) & ",0) +"


        vRsStr = vRsStr & vOriginalAmount & " WHERE LedgerCode = '" & vLedgerCode & "' " &
                    "AND SubLedgerCode = '" & vSubLedgerCode & "' AND isNull( InternalBranch , '') = '" & vInternalBranch & "'"
        If cls00Connection.UpdateData(vRsStr, vpConnStr) = False Then
            Throw New Exception("coa update error!")
        End If
    End Sub

    Public Function COA_LedgerName(ByVal pLedgerCode As String, ByVal pSubLedgerCode As String) As String
        COA_LedgerName = ""
        Dim vRsTemp As DataSet

        Try
            vRsTemp = cls00Connection.getDataSet("SELECT LedgerName FROM m02ChartOfAccounts " &
              "  WHERE LedgerCode = '" & cls00Regional.String_Filter(pLedgerCode) & "' " &
              "  AND SubLedgerCode = '" & cls00Regional.String_Filter(pSubLedgerCode) & "' ", vpConnStr)

            If vRsTemp.Tables(0).Rows.Count <= 0 Then
                COA_LedgerName = ""
            Else
                COA_LedgerName = vRsTemp.Tables(0).Rows(0)!LedgerName.ToString
            End If

            vRsTemp.Clear() : vRsTemp.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    ' Allow to update amount into GROUP & DET table based on Ledger Code for certain Period
    Public Sub COAGroup_Update(ByVal pLedgerCode As String, ByVal pPeriod As String, ByVal pBaseAmount As Double,
      Optional ByVal pGroupID As String = "", Optional ByVal pDetailID As String = "", Optional ByVal pSubLedgerCode As String = "",
      Optional ByVal pTable As String = "")
        Dim strSql As String
        Dim c As Integer

        strSql = "UPDATE " & pTable & " SET "

        If pGroupID <> "" Then
            ' Replace NULL char(if any) to 0 using function for Period01 to Period24
            For c = 1 To 24
                If pDetailID = "" Then
                    Call cls00Regional.String_ReplaceNull(pTable, "CurrentPeriod" & Format(Val(Str(c)), "00"), 0,
                      "LedgerCode", pLedgerCode, "GroupID", pGroupID, "", "", "", "")
                Else
                    Call cls00Regional.String_ReplaceNull(pTable, "CurrentPeriod" & Format(Val(Str(c)), "00"), 0,
                      "LedgerCode", pLedgerCode, "GroupID", pGroupID, "DetailID", pDetailID, "", "")
                End If
            Next c
        End If

        Select Case Right(pPeriod, 2)
            Case "01"
                strSql = strSql & "CurrentPeriod01 = Isnull(CurrentPeriod01,0) + "
            Case "02"
                strSql = strSql & "CurrentPeriod02 = Isnull(CurrentPeriod02,0) + "
            Case "03"
                strSql = strSql & "CurrentPeriod03 = Isnull(CurrentPeriod03,0) + "
            Case "04"
                strSql = strSql & "CurrentPeriod04 = Isnull(CurrentPeriod04,0) + "
            Case "05"
                strSql = strSql & "CurrentPeriod05 = Isnull(CurrentPeriod05,0) + "
            Case "06"
                strSql = strSql & "CurrentPeriod06 = Isnull(CurrentPeriod06,0) + "
            Case "07"
                strSql = strSql & "CurrentPeriod07 = Isnull(CurrentPeriod07,0) + "
            Case "08"
                strSql = strSql & "CurrentPeriod08 = Isnull(CurrentPeriod08,0) + "
            Case "09"
                strSql = strSql & "CurrentPeriod09 = Isnull(CurrentPeriod09,0) + "
            Case "10"
                strSql = strSql & "CurrentPeriod10 = Isnull(CurrentPeriod10,0) + "
            Case "11"
                strSql = strSql & "CurrentPeriod11 = Isnull(CurrentPeriod11,0) + "
            Case "12"
                strSql = strSql & "CurrentPeriod12 = Isnull(CurrentPeriod12,0) + "
            Case "13"
                strSql = strSql & "CurrentPeriod13 = Isnull(CurrentPeriod13,0) + "
            Case "14"
                strSql = strSql & "CurrentPeriod14 = Isnull(CurrentPeriod14,0) + "
            Case "15"
                strSql = strSql & "CurrentPeriod15 = Isnull(CurrentPeriod15,0) + "
            Case "16"
                strSql = strSql & "CurrentPeriod16 = Isnull(CurrentPeriod16,0) + "
            Case "17"
                strSql = strSql & "CurrentPeriod17 = Isnull(CurrentPeriod17,0) + "
            Case "18"
                strSql = strSql & "CurrentPeriod18 = Isnull(CurrentPeriod18,0) + "
            Case "19"
                strSql = strSql & "CurrentPeriod19 = Isnull(CurrentPeriod19,0) + "
            Case "20"
                strSql = strSql & "CurrentPeriod20 = Isnull(CurrentPeriod20,0) + "
            Case "21"
                strSql = strSql & "CurrentPeriod21 = Isnull(CurrentPeriod21,0) + "
            Case "22"
                strSql = strSql & "CurrentPeriod22 = Isnull(CurrentPeriod22,0) + "
            Case "23"
                strSql = strSql & "CurrentPeriod23 = Isnull(CurrentPeriod23,0) + "
            Case "24"
                strSql = strSql & "CurrentPeriod24 = Isnull(CurrentPeriod24,0) + "
        End Select

        strSql = strSql & pBaseAmount & " WHERE LedgerCode = '" & pLedgerCode & "' " &
            "AND SubLedgerCode = '" & pSubLedgerCode & "'"

        If pDetailID = "" Then
            strSql = strSql & "AND GroupID = '" & pGroupID & "' "
        Else
            strSql = strSql & "AND GroupID = '" & pGroupID & "' AND DetailID = '" & pDetailID & "' "
        End If

        If cls00Connection.UpdateData(strSql, vpConnStr) = False Then
            Throw New Exception("Update COA Group Failed!")
        End If
    End Sub

    Public Function COAGroupExist(ByVal pLedgerCode As String, ByVal pSubLedgerCode As String) As Boolean
        COAGroupExist = False

        Dim ds02COAGroup As New DataSet
        Dim strSql As String

        Try
            strSql = "SELECT * FROM m02COAGroup WHERE LedgerCode = '" & pLedgerCode & "' "
            strSql = strSql & "AND SubLedgerCode = '" & pSubLedgerCode & "' "

            ds02COAGroup = cls00Connection.getDataSet(strSql, vpConnStr)

            If ds02COAGroup.Tables(0).Rows.Count <= 0 Then
                COAGroupExist = False
            Else
                COAGroupExist = True
            End If

            ds02COAGroup.Clear()
            ds02COAGroup.Dispose()
        Catch ex As Exception
            MsgBox("<z02GL.COAGroupExist> " & ex.Message)
        End Try
    End Function

    Public Function COAGroupDetExist(ByVal pLedgerCode As String, ByVal pSubLedgerCode As String, ByVal pGroupLedger As String) As Boolean
        COAGroupDetExist = False

        Dim ds02COAGroupDet As New DataSet
        Dim strSql As String

        Try
            strSql = "SELECT * FROM m02COAGroupDet WHERE LedgerCode = '" & pLedgerCode & "' " _
              & "AND GroupID = '" & pGroupLedger & "' "
            strSql = strSql & "AND SubLedgerCode = '" & pSubLedgerCode & "' "

            ds02COAGroupDet = cls00Connection.getDataSet(strSql, vpConnStr)

            If ds02COAGroupDet.Tables(0).Rows.Count <= 0 Then
                COAGroupDetExist = False
            Else
                COAGroupDetExist = True
            End If

            ds02COAGroupDet.Clear()
            ds02COAGroupDet.Dispose()
        Catch ex As Exception
            MsgBox("<z02GL.COAGroupDetExist> " & ex.Message)
        End Try
    End Function

#End Region

#Region "02Setup"

    Public Function InitSqlCode(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode = 0

        Try
            If cls00Connection.UpdateData("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", vpConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",GLID) VALUES ('" & strSysPrefix & "','" & pSqlField2Value & " ','SYSG')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z02GL.InitSqlCode> " & ex.Message)
        End Try
    End Function

    Function Gl_Exist(ByVal vGl As String) As Boolean
        Try
            Dim vpDs02GlSel = New DataSet
            vpDs02GlSel = cls00Connection.getDataSet("SELECT GlId FROM m02Gl WHERE GlId = '" & cls00Regional.String_Filter(vGl) & "'", vpConnStr)

            If vpDs02GlSel.Tables(0).Rows.Count <= 0 Then
                Gl_Exist = False
            Else
                vpSearchItem1 = ""
                Gl_Exist = True
                vpSearchItem1 = cls00Regional.String_Filter(vpDs02GlSel.Tables(0).Rows(0)!GlId)
            End If
            vpDs02GlSel.Clear()
            vpDs02GlSel.Dispose()
        Catch ex As Exception
            MsgBox("<z02GL.Gl_Exist> " & ex.Message)
            Gl_Exist = False
        End Try
    End Function


    Public Function GL_LedgerType_Exist(ByVal Type As String) As Boolean
        GL_LedgerType_Exist = False
        If Type = "" Then Exit Function
        Dim Ds As New DataSet
        Ds = cls00Connection.getDataSet("SELECT * FROM m02Gl where GlId='" & cls00Regional.String_Filter(Type) & "'")
        If RowCount(Ds) > 0 Then
            GL_LedgerType_Exist = True
        End If
        Ds.Clear()
        Ds.Dispose()
    End Function

    Public Function GL_LedgerType_Range(ByVal Type As String, ByVal Ledgercode As String) As Boolean
        GL_LedgerType_Range = False
        If Type = "" Then Exit Function
        If Ledgercode = "" Then Exit Function
        Dim Ds As New DataSet
        Ds = cls00Connection.getDataSet("SELECT * FROM m02Gl where GlId='" & cls00Regional.String_Filter(Type) & "'")
        If RowCount(Ds) > 0 Then
            If Val(Ledgercode) >= Val(GetDsValue(Ds, "LedgerFrom")) And Val(Ledgercode) <= Val(GetDsValue(Ds, "LedgerTo")) Then
                GL_LedgerType_Range = True
            End If
            vpSearchItem1 = Val(GetDsValue(Ds, "LedgerFrom"))
            vpSearchItem2 = Val(GetDsValue(Ds, "LedgerTo"))
        End If
        Ds.Clear()
        Ds.Dispose()
    End Function
#End Region
    Public Function Get_SubRef(ByVal vModule As String, ByVal vSubCode As String, ByVal vCodeDetail As String) As String
        Get_SubRef = ""
        Dim sTblDetail As String
        Dim dsDetail As New DataSet
        Select Case vModule
            Case "APIN"
                sTblDetail = "m02payabledet"
            Case "ARIN"
                sTblDetail = "m02salesdet"
            Case "PAYV"
                sTblDetail = "m02payvdet"
            Case "RECV"
                sTblDetail = "m02recvdet"
            Case Else
                Exit Function
        End Select

        dsDetail = cls00Connection.getDataSet("select * from " & sTblDetail & " where code=" & vCodeDetail)
        If RowCount(dsDetail) <= 0 Then Exit Function
        vSubCode = GetDsValue(dsDetail, "SubCode")

        Select Case vModule
            Case "APIN"
                Select Case vSubCode
                    Case "PROJ", "LWCS", "DISB", "GRNT"
                    Case Else
                        Get_SubRef = GetDsValue(dsDetail, "CostCode")
                End Select
            Case "ARIN"
                Select Case vSubCode
                    Case "PROJ", "STCK", "LWCS", "LWPF"
                    Case Else
                        Get_SubRef = GetDsValue(dsDetail, "CostCode")
                End Select
            Case "PAYV"
                Select Case vSubCode
                    Case "APIN", "PROJ", "LWCL", "LWCS"
                    Case "HPFS"
                        Get_SubRef = GetDsValue(dsDetail, "ItemCode")
                    Case Else
                        Get_SubRef = GetDsValue(dsDetail, "CostCode")
                End Select
            Case "RECV"
                Select Case vSubCode
                    Case "ARIN", "LWCL", "LWCS"
                    Case Else
                        Get_SubRef = GetDsValue(dsDetail, "CostCode")
                End Select
        End Select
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
            Throw ex
        End Try
    End Function

    Private Function AllQuantity(ByVal stockid As String, ByVal VoucherNumber As String, ByVal CostCode As String, ByVal ItemCode As String) As Double
        On Error GoTo ErrorHandle
        If stockid = "" Or VoucherNumber = "" Then AllQuantity = 0 : Exit Function
        Dim DsTemp As DataSet
        'DsTemp = New ADODB.Recordset
        DsTemp = cls00Connection.getDataSet("select sum(Quantity) AS SUMQTY from m02salesdet where VoucherNumber='" & cls00Regional.String_Filter(VoucherNumber) & "' and SubCode='STCK' and reftype='" & cls00Regional.String_Filter(stockid) & "' and CostCode='" & cls00Regional.String_Filter(CostCode) & "' and itemcode='" & cls00Regional.String_Filter(ItemCode) & "'")
        If DsTemp.Tables(0).Rows.Count > 0 Then
            AllQuantity = Val(GetDsValue(DsTemp, "SUMQTY"))
        Else
            AllQuantity = 0
        End If
        DsTemp.Clear()
        DsTemp.Dispose()

        Exit Function
ErrorHandle:
        'Call Error_Save("AllQuantity", Err.Number, Err.Description, "AllQuantity")
    End Function

    ' Retrieve GoGL Desription based on module,subcode, voucher number and unique_Code_of_detail_table
    Public Function Get_ZVTDesc(ByVal vModule As String, ByVal vSubCode As String, ByVal vVoucherNo As String, Optional ByVal vCodeDetail As String = "") As String
        Get_ZVTDesc = ""

        Dim sDesc As String = ""
        Dim sTblHeader As String = ""
        Dim sFld As String = ""
        Dim sTblDetail As String = ""
        Dim sSQL As String
        Dim ds As DataSet = Nothing

        Select Case UCase$(vModule)
            Case "JRNV"
                sTblHeader = "m02Jrnv"
                sTblDetail = "m02JrnvDet"

                Select Case vSubCode
                    Case "JRNV"
                        'sFld = vppJrnvGoGLJrnv
                    Case "DIST"
                        'sFld = vppJrnvGoGLDist
                    Case "APIN"
                        'sFld = vppJrnvGOGLApin
                    Case "APLD"
                        'sFld = vppJrnvGoGLApld
                    Case "GSTI"
                        'sFld = vppJrnvGoGLGsti
                End Select

            Case "PAYV"
                sTblHeader = "m02Payv"
                sTblDetail = "m02PayvDet"

                Select Case vSubCode
                    Case "PAYV"
                        'sFld = vppPayvGoGLPayv
                    Case "DIST"
                        'sFld = vppPayvGoGLDist
                    Case "APIN"
                        'sFld = vppPayvGOGLApin
                    Case "APLD"
                        'sFld = vppPAYVGoGLApld
                    Case "GSTI"
                        'sFld = vppPayvGoGLGsti
                    Case "VEPU"
                        'sFld = vppPayvGoGLVepu
                    Case "VESL"
                        'sFld = vppPayvGoGLVesl
                    Case "VECM"
                        'sFld = vppPayvGoGLVecm
                    Case "VEST"
                        Dim strSqlFront As String = "SELECT * FROM m01GoGLDesc WHERE "
                        ds = cls00Connection.getDataSet(strSqlFront & " Module='PAYV' AND SubCode='VEST'", vpConnStr)
                        If ds.Tables(0).Rows.Count > 0 Then vppPayvDescVEST = ds.Tables(0).Rows(0)!ZVT_Desc.ToString
                        sFld = vppPayvDescVEST
                        'sFld = vppPayvGoGLVest
                End Select

            Case "RECV"
                sTblHeader = "m02Recv"
                sTblDetail = "m02RecvDet"

                Select Case vSubCode
                    Case "RECV"
                        'sFld = vppRecvGoGLRecv
                    Case "DIST"
                        'sFld = vppRecvGoGLDist
                    Case "ARIN"
                        'sFld = vppRecvGoGLArin
                    Case "ARLD"
                        'sFld = vppRecvGoGLArld
                    Case "GSTO"
                        'sFld = vppRecvGoGLGsto
                    Case "VEPU"
                        'sFld = vppRecvGoGLVepu
                    Case "VESL"
                        'sFld = vppRecvGoGLVesl
                    Case "VECM"
                        'sFld = vppRecvGoGLVecm
                    Case "VEST"
                        'sFld = vppRecvGoGLVest
                End Select

            Case "ARIN"
                sTblHeader = "m02Sales"
                sTblDetail = "m02SalesDet"

                Select Case vSubCode
                    Case "ARIN"
                        'sFld = vppArinGoGLArin
                    Case "DIST"
                        'sFld = vppArinGoGLDist
                    Case "STCK"
                        'sFld = vppArinGoGLStck
                    Case "GSTO"
                        'sFld = vppArinGoGLGsto
                End Select

            Case "APIN"
                sTblHeader = "m02Payable"
                sTblDetail = "m02PayableDet"

                Select Case vSubCode
                    Case "APIN"
                        'sFld = vppApinGoGLApin
                    Case "DIST"
                        'sFld = vppApinGoGLDist
                    Case "GRNT"
                        'sFld = vppApinGoGLGrnt
                    Case "GSTI"
                        'sFld = vppApinGoGLGsti
                End Select
        End Select

        If sFld = "" Then
            Return ""
            Exit Function
        End If

        Try
            sSQL = "SELECT " & sFld & " AS ZVTDesc FROM " & sTblHeader & "," & sTblDetail &
                    " WHERE " & sTblHeader & ".VoucherNumber=" & sTblDetail & ".VoucherNumber" &
                    " AND " & sTblDetail & ".Code=" & vCodeDetail
            ds = cls00Connection.getDataSet(sSQL, vpConnStr)

            If ds.Tables(0).Rows.Count > 0 Then
                sDesc = ds.Tables(0).Rows(0)!ZVTDesc.ToString
            End If
            'End If
        Catch ex As Exception
            Throw ex
        End Try

        Get_ZVTDesc = sDesc

        ds.Clear()
        ds.Dispose()
    End Function
    Private Function pCheckIsMultipleBlockDiscountType()
        Dim multiple = 0
        If GSBlockLinkWithHP = True Then
            multiple = multiple + 1
        Else

        End If
        If GSBlockLinkWithRental = True Then
            multiple = multiple + 1
        Else

        End If
        If GSBlockStandalone = True Then
            multiple = multiple + 1
        Else

        End If
        Return multiple > 1
    End Function
    Private Function BlockDiscountPrincipalLedger(BlockNo As String)
        Dim ledger = vppLedgerZbdFnprin
        Dim dsBlock = cls00Connection.getDataSetZW("select SourceFrom from hpbveh01 where BLOCKNO='" & BlockNo & "' ")
        Dim SourceFrom = GetDsValue(dsBlock, "SourceFrom")
        Dim BdOrSdOrRt = ""
        If SourceFrom = "HP" Then BdOrSdOrRt = "WithHP" Else If SourceFrom.StartsWith("HIRE") Then BdOrSdOrRt = "WithRental" Else BdOrSdOrRt = ""
        If pCheckIsMultipleBlockDiscountType() = True Then
            If BdOrSdOrRt = "WithHP" And GSBdPrincipal <> "" Then
                ledger = GSBdPrincipal
            ElseIf BdOrSdOrRt = "WithRental" And GSRtPrincipal <> "" Then
                ledger = GSRtPrincipal
            ElseIf BdOrSdOrRt = "" And GSSdPrincipal <> "" Then
                ledger = GSSdPrincipal
            End If
        End If
        Return ledger
    End Function
    Private Function BlockDiscountInterestLedger(BlockNo As String)
        Dim ledger = vppLedgerZbdFnint
        Dim dsBlock = cls00Connection.getDataSetZW("select SourceFrom from hpbveh01 where BLOCKNO='" & BlockNo & "' ")
        Dim SourceFrom = GetDsValue(dsBlock, "SourceFrom")
        Dim BdOrSdOrRt = ""
        If SourceFrom = "HP" Then BdOrSdOrRt = "WithHP" Else If SourceFrom.StartsWith("HIRE") Then BdOrSdOrRt = "WithRental" Else BdOrSdOrRt = ""
        If pCheckIsMultipleBlockDiscountType() = True Then
            If BdOrSdOrRt = "WithHP" And GSBdInterest <> "" Then
                ledger = GSBdInterest
            ElseIf BdOrSdOrRt = "WithRental" And GSRtInterest <> "" Then
                ledger = GSRtInterest
            ElseIf BdOrSdOrRt = "" And GSSdInterest <> "" Then
                ledger = GSSdInterest
            End If
        End If
        Return ledger
    End Function
    Private Function BlockDiscountLateIntLedger(BlockNo As String)
        Dim ledger = vppLedgerZbdFnlte
        Dim dsBlock = cls00Connection.getDataSetZW("select SourceFrom from hpbveh01 where BLOCKNO='" & BlockNo & "' ")
        Dim SourceFrom = GetDsValue(dsBlock, "SourceFrom")
        Dim BdOrSdOrRt = ""
        If SourceFrom = "HP" Then BdOrSdOrRt = "WithHP" Else If SourceFrom.StartsWith("HIRE") Then BdOrSdOrRt = "WithRental" Else BdOrSdOrRt = ""
        If pCheckIsMultipleBlockDiscountType() = True Then
            If BdOrSdOrRt = "WithHP" And GSBdLateInt <> "" Then
                ledger = GSBdLateInt
            ElseIf BdOrSdOrRt = "WithRental" And GSRtLateInt <> "" Then
                ledger = GSRtLateInt
            ElseIf BdOrSdOrRt = "" And GSSdLateInt <> "" Then
                ledger = GSSdLateInt
            End If
        End If
        Return ledger
    End Function
    Private Function BlockDiscountUnearnIntLedger(BlockNo As String)
        Dim ledger = vppLedgerZbdFnIntUnEarn
        Dim dsBlock = cls00Connection.getDataSetZW("select SourceFrom from hpbveh01 where BLOCKNO='" & BlockNo & "' ")
        Dim SourceFrom = GetDsValue(dsBlock, "SourceFrom")
        Dim BdOrSdOrRt = ""
        If SourceFrom = "HP" Then BdOrSdOrRt = "WithHP" Else If SourceFrom.StartsWith("HIRE") Then BdOrSdOrRt = "WithRental" Else BdOrSdOrRt = ""
        If pCheckIsMultipleBlockDiscountType() = True Then
            If BdOrSdOrRt = "WithHP" And GSBdUnearnInt <> "" Then
                ledger = GSBdUnearnInt
            ElseIf BdOrSdOrRt = "WithRental" And GSRtUnearnInt <> "" Then
                ledger = GSRtUnearnInt
            ElseIf BdOrSdOrRt = "" And GSSdUnearnInt <> "" Then
                ledger = GSSdUnearnInt
            End If
        End If
        Return ledger
    End Function
    Private Function BlockDiscountSettGainLossLedger(BlockNo As String)
        Dim ledger = vppLedgerZbdFnsett
        Dim dsBlock = cls00Connection.getDataSetZW("select SourceFrom from hpbveh01 where BLOCKNO='" & BlockNo & "' ")
        Dim SourceFrom = GetDsValue(dsBlock, "SourceFrom")
        Dim BdOrSdOrRt = ""
        If SourceFrom = "HP" Then BdOrSdOrRt = "WithHP" Else If SourceFrom.StartsWith("HIRE") Then BdOrSdOrRt = "WithRental" Else BdOrSdOrRt = ""
        If pCheckIsMultipleBlockDiscountType() = True Then
            If BdOrSdOrRt = "WithHP" And GSBdSettGainLoss <> "" Then
                ledger = GSBdSettGainLoss
            ElseIf BdOrSdOrRt = "WithRental" And GSRtSettGainLoss <> "" Then
                ledger = GSRtSettGainLoss
            ElseIf BdOrSdOrRt = "" And GSSdSettGainLoss <> "" Then
                ledger = GSSdSettGainLoss
            End If
        End If
        Return ledger
    End Function
    Private Function BlockDiscountLoanDisbLedger(BlockNo As String)
        Dim ledger = vppLedgerZbdFnprin
        Dim dsBlock = cls00Connection.getDataSetZW("select SourceFrom from hpbveh01 where BLOCKNO='" & BlockNo & "' ")
        Dim SourceFrom = GetDsValue(dsBlock, "SourceFrom")
        Dim BdOrSdOrRt = ""
        If SourceFrom = "HP" Then BdOrSdOrRt = "WithHP" Else If SourceFrom.StartsWith("HIRE") Then BdOrSdOrRt = "WithRental" Else BdOrSdOrRt = ""
        If pCheckIsMultipleBlockDiscountType() = True Then
            If BdOrSdOrRt = "WithHP" And GSBdLoanDisb <> "" Then
                ledger = GSBdLoanDisb
            ElseIf BdOrSdOrRt = "WithRental" And GSRtLoanDisb <> "" Then
                ledger = GSRtLoanDisb
            ElseIf BdOrSdOrRt = "" And GSSdLoanDisb <> "" Then
                ledger = GSSdLoanDisb
            End If
        End If
        Return ledger
    End Function
End Class
