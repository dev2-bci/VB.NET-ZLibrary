Imports ZLibrary
Imports System.Data.SqlClient
Imports System.IO
Imports ZSelection
Imports System.Windows.Forms
Imports Z21Rental

Public Class z21Hire
    Public Function m21Hire_Exist(ByVal pHireAgmt As String) As Boolean
        m21Hire_Exist = False
        Try
            Dim vSql As String
            Dim ds As New DataSet

            vSql = "SELECT * FROM m21Hire WHERE HireAgmt = '" & cls00Regional.String_Filter(pHireAgmt) & "' "
            ds = cls00Connection.getDataSet(vSql, vpConnStr)

            If ds.Tables(0).Rows.Count <= 0 Then
                m21Hire_Exist = False
                vpSearchItem1 = ""
            Else
                m21Hire_Exist = True
                vpSearchItem1 = cls00Regional.Nothing_toString(ds.Tables(0).Rows(0)!LocCode)
            End If
            ds.Clear()
            ds.Dispose()
        Catch ex As Exception
            MsgBox("<z21Hire.m21Hire_Exist> " & ex.Message)
        End Try
    End Function

    Public Function m21ReplaceAssets_Exist(ByVal pNote As String, ByVal pAssetNo As String) As Boolean
        m21ReplaceAssets_Exist = False
        Try
            Dim vSql As String
            Dim vDsTemp As New DataSet

            vSql = "SELECT * FROM m21ReplaceAssets WHERE Note = '" & cls00Regional.String_Filter(pNote) & "' " &
                "AND (AssetNo1 = '" & cls00Regional.String_Filter(pAssetNo) & "' OR AssetNo2 = '" & cls00Regional.String_Filter(pAssetNo) & "') "
            vDsTemp = cls00Connection.getDataSet(vSql, vpConnStr)

            If vDsTemp.Tables(0).Rows.Count <= 0 Then
                m21ReplaceAssets_Exist = False
            Else
                m21ReplaceAssets_Exist = True
            End If
            vDsTemp.Clear()
            vDsTemp.Dispose()

        Catch ex As Exception
            MsgBox("<z21Hire.m21ReplaceAssets_Exist> " & ex.Message)
        End Try
    End Function

    Public Function m21Hire_AgmtDate(ByVal pHireAgmt As String) As String
        Try
            Dim vSql As String
            Dim vRsTemp As New DataSet

            vSql = "SELECT AgmtDate FROM m21Hire WHERE HireAgmt = '" & cls00Regional.String_Filter(pHireAgmt) & "'"
            vRsTemp = cls00Connection.getDataSet(vSql, vpConnStr)

            If vRsTemp.Tables(0).Rows.Count <= 0 Then
                m21Hire_AgmtDate = ""
            Else
                m21Hire_AgmtDate = cls00Regional.Nothing_toString(vRsTemp.Tables(0).Rows(0)!AgmtDate)
            End If
        Catch ex As Exception
            MsgBox("<z21Hire.m21Hire_AgmtDate> " & ex.Message)
            m21Hire_AgmtDate = ""
        End Try
    End Function

    Public Sub m21HireAssets_Rates(ByVal pHireAgmt As String)
        Try
            Dim vSql As String, LNMarketValue As Double, LNnoAsset As Integer
            Dim vRsTemp As New DataSet

            'Get Total Market Value and No. of Assets for the Hire Agmt
            vSql = "SELECT SUM(B.MarketValue) AS M, COUNT(*) as N FROM m21HireAssets A,m09Asset B WHERE A.AssetNo=B.AssetNo " &
                   "AND A.HireAgmt = '" & cls00Regional.String_Filter(pHireAgmt) & "' "
            vRsTemp = cls00Connection.getDataSet(vSql, vpConnStr)
            If vRsTemp.Tables(0).Rows.Count <= 0 Then Exit Sub

            LNMarketValue = Val(cls00Regional.Nothing_toString(vRsTemp.Tables(0).Rows(0)!M))
            LNnoAsset = Val(cls00Regional.Nothing_toString(vRsTemp.Tables(0).Rows(0)!N))
            vSql = ""

            If LNMarketValue = 0 Then
                If LNnoAsset = 0 Then
                    Exit Sub
                Else
                    vSql = "UPDATE m21HireAssets SET DailyRate=A.DailyRate/" & LNnoAsset & ", " &
                                                    "WeeklyRate=A.WeeklyRate/" & LNnoAsset & ", " &
                                                    "BiWeeklyRate=A.BiWeeklyRate/" & LNnoAsset & ", " &
                                                    "MonthlyRate=A.MonthlyRate/" & LNnoAsset & " " &
                           "FROM m21Hire A, m21HireAssets B WHERE A.HireAgmt=B.HireAgmt " &
                           "AND B.HireAgmt = '" & cls00Regional.String_Filter(pHireAgmt) & "' "
                End If
            Else
                vSql = "UPDATE m21HireAssets SET DailyRate=A.DailyRate*C.MarketValue/" & LNMarketValue & ", " &
                                                "WeeklyRate=A.WeeklyRate*C.MarketValue/" & LNMarketValue & ", " &
                                                "BiWeeklyRate=A.BiWeeklyRate*C.MarketValue/" & LNMarketValue & ", " &
                                                "MonthlyRate=A.MonthlyRate*C.MarketValue/" & LNMarketValue & " " &
                        "FROM m21Hire A, m21HireAssets B, m09Asset C WHERE A.HireAgmt=B.HireAgmt AND B.AssetNo=C.AssetNo " &
                        "AND B.HireAgmt = '" & cls00Regional.String_Filter(pHireAgmt) & "' "
            End If

            If cls00Connection.UpdateData(vSql, vpConnStr) = False Then MsgBox("UPDATE ERROR!")

        Catch ex As Exception
            MsgBox("<z21Hire.m21HireAssets_Rates> " & ex.Message)
        End Try
    End Sub

    Public Function m21Hire_LastReplacementNote(ByVal pHireAgmt As String) As String
        Try
            Dim vRsTemp As New DataSet
            vRsTemp = cls00Connection.getDataSet("SELECT Top 1 * FROM m21ReplaceNote WHERE HireAgmt = '" &
                cls00Regional.String_Filter(pHireAgmt) & "' AND Status = 'P' ORDER BY Docudate DESC, Note DESC", vpConnStr)
            If vRsTemp.Tables(0).Rows.Count <= 0 Then
                m21Hire_LastReplacementNote = ""
            Else
                m21Hire_LastReplacementNote = cls00Regional.Nothing_toString(vRsTemp.Tables(0).Rows(0)!note)
            End If
            vRsTemp.Clear()
            vRsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z21Hire.m21Hire_LastReplacementNote> " & ex.Message)
            m21Hire_LastReplacementNote = ""
        End Try
    End Function

    Public Function m21Hire_LastReturnNote(ByVal pHireAgmt As String) As String
        Try

            Dim vRsTemp As New DataSet
            vRsTemp = cls00Connection.getDataSet("SELECT Top 1 * FROM m21ReturnNote WHERE HireAgmt = '" &
                cls00Regional.String_Filter(pHireAgmt) & "' And Status not in ('O','V') ORDER BY Docudate DESC, Note DESC", vpConnStr)

            If vRsTemp.Tables(0).Rows.Count <= 0 Then
                m21Hire_LastReturnNote = ""
            Else
                m21Hire_LastReturnNote = cls00Regional.Nothing_toString(vRsTemp.Tables(0).Rows(0)!note)
            End If
            vRsTemp.Clear()
            vRsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z21Hire.m21Hire_LastReturnNote> " & ex.Message)
            m21Hire_LastReturnNote = ""
        End Try
    End Function

    Public Function m21Hire_LastMoveNote(ByVal pHireAgmt As String) As String
        Try

            Dim vRsTemp As New DataSet
            vRsTemp = cls00Connection.getDataSet("SELECT Top 1 * FROM m21MoveNote WHERE HireAgmt = '" &
                cls00Regional.String_Filter(pHireAgmt) & "' And Status='P' ORDER BY Docudate DESC, Note DESC", vpConnStr)

            If vRsTemp.Tables(0).Rows.Count <= 0 Then
                m21Hire_LastMoveNote = ""
            Else
                m21Hire_LastMoveNote = cls00Regional.Nothing_toString(vRsTemp.Tables(0).Rows(0)!note)
            End If
            vRsTemp.Clear()
            vRsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z21Hire.m21Hire_LastMoveNote> " & ex.Message)
            m21Hire_LastMoveNote = ""
        End Try
    End Function

    Public Function m21HireAssets_Exist(ByVal pHireAgmt As String, ByVal pAssetNo As String) As Boolean
        Try
            Dim vSql As String
            Dim vDsTemp As New DataSet

            vSql = "SELECT * FROM m21HireAssets WHERE HireAgmt = '" & cls00Regional.String_Filter(pHireAgmt) & "' " &
                "AND AssetNO = '" & cls00Regional.String_Filter(pAssetNo) & "' "
            vDsTemp = cls00Connection.getDataSet(vSql, vpConnStr)

            If vDsTemp.Tables(0).Rows.Count <= 0 Then
                m21HireAssets_Exist = False
            Else
                m21HireAssets_Exist = True
            End If
            vDsTemp.Clear()
            vDsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z21Hire.m21HireAssets_Exist> " & ex.Message)
            m21HireAssets_Exist = False
        End Try
    End Function

    Public Function m21ItemMoveMentHistory_Insert(ByVal RentalItemID As String, ByVal Source As String, ByVal SourceID As String,
                                                  ByVal ItemSN As String, ByVal ItemCode As String, ByVal ItemBrand As String,
                                                  ByVal ItemModel As String, ByVal ItemCaps As String, ByVal ItemSqlID As String,
                                                  ByVal InOut As String, ByVal DocReference As String, ByVal RentRef As String,
                                                  ByVal RefType As String, ByVal RefDate As String, ByVal QtyIn As Double,
                                                  ByVal QtyOut As Double, ByVal EntryStaff As String, ByVal EntryDate As DateTime,
                                                  ByVal DATEOUT As String, ByVal TIMEOUT As String, ByVal DATEIN As String, ByVal TIMEIN As String,
                                                  ByVal STATUS As String, ByVal NewOpStatus As String, ByVal ContactType As String,
                                                  ByVal CUSTCODE As String, ByVal CUSTNAME As String, ByVal RunMeter As String, ByVal FuelLevel As Decimal, ByVal ActionX As String, Optional ByVal RentItemImgStatus As Byte() = Nothing) As Boolean
        m21ItemMoveMentHistory_Insert = False
        ' Establish Connection
        Dim conn As New SqlConnection(vpConnStr)
        Try
            Dim strSql As String = " Insert into m21ItemMoveMentHistory ( " &
                                    " RentalItemID,Source,SourceID,ItemSN,ItemCode,ItemBrand,ItemModel,ItemCaps,ItemSqlID,InOut,DocReference,RentRef," &
                                    " RefType,RefDate,QtyIn,QtyOut,EntryStaff,EntryDate,DATEOUT,TIMEOUT,DATEIN,TIMEIN,STATUS,NewOpStatus,ContactType,CUSTCODE,CUSTNAME,RunMeter,FuelLevel,RentItemImgStatus,ActionX) values(" &
                                    " @RentalItemID,@Source,@SourceID,@ItemSN,@ItemCode,@ItemBrand,@ItemModel,@ItemCaps,@ItemSqlID,@InOut,@DocReference,@RentRef," &
                                    " @RefType,@RefDate,@QtyIn,@QtyOut,@EntryStaff,@EntryDate,@DATEOUT,@TIMEOUT,@DATEIN,@TIMEIN,@STATUS,@NewOpStatus,@ContactType,@CUSTCODE,@CUSTNAME,@RunMeter,@FuelLevel,@RentItemImgStatus,@ActionX)"
            conn.Open()

            ' Create SQL Command
            Dim MyCommand As SqlCommand = conn.CreateCommand()
            MyCommand.CommandText = strSql

            ' Add Parameter
            MyCommand.Parameters.Add(New SqlParameter("@RentalItemID", SqlDbType.NVarChar))
            MyCommand.Parameters.Add(New SqlParameter("@Source", SqlDbType.NVarChar))
            MyCommand.Parameters.Add(New SqlParameter("@SourceID", SqlDbType.NVarChar))
            MyCommand.Parameters.Add(New SqlParameter("@ItemSN", SqlDbType.NVarChar))
            MyCommand.Parameters.Add(New SqlParameter("@ItemCode", SqlDbType.NVarChar))
            MyCommand.Parameters.Add(New SqlParameter("@ItemBrand", SqlDbType.NVarChar))
            MyCommand.Parameters.Add(New SqlParameter("@ItemModel", SqlDbType.NVarChar))
            MyCommand.Parameters.Add(New SqlParameter("@ItemCaps", SqlDbType.NVarChar))
            MyCommand.Parameters.Add(New SqlParameter("@ItemSqlID", SqlDbType.NVarChar))
            MyCommand.Parameters.Add(New SqlParameter("@InOut", SqlDbType.NVarChar))
            MyCommand.Parameters.Add(New SqlParameter("@DocReference", SqlDbType.NVarChar))
            MyCommand.Parameters.Add(New SqlParameter("@RentRef", SqlDbType.NVarChar))
            MyCommand.Parameters.Add(New SqlParameter("@RefType", SqlDbType.NVarChar))
            MyCommand.Parameters.Add(New SqlParameter("@RefDate", SqlDbType.DateTime))
            MyCommand.Parameters.Add(New SqlParameter("@QtyIn", SqlDbType.Decimal))
            MyCommand.Parameters.Add(New SqlParameter("@QtyOut", SqlDbType.Decimal))
            MyCommand.Parameters.Add(New SqlParameter("@EntryStaff", SqlDbType.NVarChar))
            MyCommand.Parameters.Add(New SqlParameter("@EntryDate", SqlDbType.DateTime))

            MyCommand.Parameters.Add(New SqlParameter("@DATEOUT", SqlDbType.DateTime))
            MyCommand.Parameters.Add(New SqlParameter("@TIMEOUT", SqlDbType.NVarChar))
            MyCommand.Parameters.Add(New SqlParameter("@DATEIN", SqlDbType.DateTime))
            MyCommand.Parameters.Add(New SqlParameter("@TIMEIN", SqlDbType.NVarChar))
            MyCommand.Parameters.Add(New SqlParameter("@STATUS", SqlDbType.NVarChar))
            MyCommand.Parameters.Add(New SqlParameter("@NewOpStatus", SqlDbType.NVarChar))
            MyCommand.Parameters.Add(New SqlParameter("@ContactType", SqlDbType.NVarChar))
            MyCommand.Parameters.Add(New SqlParameter("@CUSTCODE", SqlDbType.NVarChar))
            MyCommand.Parameters.Add(New SqlParameter("@CUSTNAME", SqlDbType.NVarChar))
            '[/jiancheng] 20130807 ST201308-040
            MyCommand.Parameters.Add(New SqlParameter("@RunMeter", SqlDbType.NVarChar)).Value = RunMeter
            MyCommand.Parameters.Add(New SqlParameter("@FuelLevel", SqlDbType.Decimal)).Value = FuelLevel
            '[jiancheng/] 20130807 ST201308-040
            MyCommand.Parameters.Add(New SqlParameter("@RentItemImgStatus", SqlDbType.Image)).Value = IIf(RentItemImgStatus Is Nothing, DBNull.Value, RentItemImgStatus) '[jiancheng] 20130802 ST201308-010
            MyCommand.Parameters.Add(New SqlParameter("@ActionX", SqlDbType.NVarChar)).Value = ActionX

            Dim refdste As String
            If RefDate = "01/01/0001 12:00:00 AM" Or RefDate = "" Or IsDate(RefDate) = False Then
                refdste = ""
            Else
                If RefType = "REMN" Then
                    refdste = CDate(Left(RefDate, 10) & " " & IIf(ActionX = "UPDATE", TIMEIN, TIMEOUT))
                Else
                    refdste = CDate(Left(RefDate, 10) & " " & IIf(InOut = "IN", TIMEIN, TIMEOUT))
                End If
            End If

            Dim DATEOUTx As String
            If DATEOUT = "01/01/0001 12:00:00 AM" Or DATEOUT = "" Or IsDate(DATEOUT) = False Then
                DATEOUTx = ""
            Else
                DATEOUTx = CDate(DATEOUT)
            End If

            Dim DATEINx As String
            If DATEIN = "01/01/0001 12:00:00 AM" Or DATEIN = "" Or IsDate(DATEIN) = False Then
                DATEINx = ""
            Else
                DATEINx = CDate(DATEIN)
            End If

            ' Set Parameter 
            MyCommand.Parameters("@RentalItemID").Value = cls00Regional.Nothing_toString(RentalItemID)
            MyCommand.Parameters("@Source").Value = cls00Regional.Nothing_toString(Source)
            MyCommand.Parameters("@SourceID").Value = cls00Regional.Nothing_toString(SourceID)
            MyCommand.Parameters("@ItemSN").Value = cls00Regional.Nothing_toString(ItemSN)
            MyCommand.Parameters("@ItemCode").Value = cls00Regional.Nothing_toString(ItemCode)
            MyCommand.Parameters("@ItemBrand").Value = cls00Regional.Nothing_toString(ItemBrand)
            MyCommand.Parameters("@ItemModel").Value = cls00Regional.Nothing_toString(ItemModel)
            MyCommand.Parameters("@ItemCaps").Value = cls00Regional.Nothing_toString(ItemCaps)
            MyCommand.Parameters("@ItemSqlID").Value = Val(cls00Regional.Nothing_toString(ItemSqlID))
            MyCommand.Parameters("@InOut").Value = cls00Regional.Nothing_toString(InOut)
            MyCommand.Parameters("@DocReference").Value = cls00Regional.Nothing_toString(DocReference)
            MyCommand.Parameters("@RentRef").Value = cls00Regional.Nothing_toString(RentRef)
            MyCommand.Parameters("@RefType").Value = cls00Regional.Nothing_toString(RefType)
            MyCommand.Parameters("@RefDate").Value = IIf(refdste = "", DBNull.Value, refdste)
            MyCommand.Parameters("@QtyIn").Value = Val(cls00Regional.Nothing_toString(QtyIn))
            MyCommand.Parameters("@QtyOut").Value = Val(cls00Regional.Nothing_toString(QtyOut))
            MyCommand.Parameters("@EntryStaff").Value = cls00Regional.Nothing_toString(EntryStaff)
            MyCommand.Parameters("@EntryDate").Value = IIf(IsDate(EntryDate), EntryDate, DBNull.Value)
            MyCommand.Parameters("@DATEOUT").Value = IIf(DATEOUTx = "", DBNull.Value, DATEOUTx)
            MyCommand.Parameters("@TIMEOUT").Value = cls00Regional.Nothing_toString(TIMEOUT)
            MyCommand.Parameters("@DATEIN").Value = IIf(DATEINx = "", DBNull.Value, DATEINx)
            MyCommand.Parameters("@TIMEIN").Value = cls00Regional.Nothing_toString(TIMEIN)
            MyCommand.Parameters("@STATUS").Value = cls00Regional.Nothing_toString(STATUS)
            MyCommand.Parameters("@NewOpStatus").Value = cls00Regional.Nothing_toString(NewOpStatus)
            MyCommand.Parameters("@ContactType").Value = cls00Regional.Nothing_toString(ContactType)
            MyCommand.Parameters("@CUSTCODE").Value = cls00Regional.Nothing_toString(CUSTCODE)
            MyCommand.Parameters("@CUSTNAME").Value = cls00Regional.Nothing_toString(CUSTNAME)

            ' Execute SQL Query
            MyCommand.ExecuteNonQuery()
            m21ItemMoveMentHistory_Insert = True
        Catch ex As Exception
            Throw New Exception("<z21Hire.m21ItemMoveMentHistory_Insert> " & ex.Message)
        Finally
            ' Close Connection
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        End Try
    End Function

    Public Function m21ItemMoveMentHistory_Delete(ByVal DocReference As String, ByVal pActionX As String) As Boolean
        m21ItemMoveMentHistory_Delete = False
        Try
            If cls00Connection.UpdateData("delete from m21ItemMoveMentHistory where DocReference='" & cls00Regional.Nothing_toString(DocReference) & "' And ActionX='" & cls00Regional.String_Filter(pActionX) & "'", vpConnStr) = True Then
                m21ItemMoveMentHistory_Delete = True
            End If
        Catch ex As Exception
            MsgBox("<z21Hire.m21ItemMoveMentHistory_Delete> " & ex.Message)
        End Try
    End Function

    Public Function m21MoveNote_Exist(ByVal pHireAgmt As String, Optional ByVal pStatus As String = "") As Boolean
        Try
            Dim vSql As String
            Dim vds21MoveNoteSel As New DataSet

            vSql = "SELECT * FROM m21MoveNote WHERE HireAgmt = '" & cls00Regional.String_Filter(pHireAgmt) & "' " &
                " Order By DocuDate,Note "

            If pStatus <> "" Then
                vSql = "SELECT * FROM m21MoveNote WHERE HireAgmt = '" & cls00Regional.String_Filter(pHireAgmt) & "' " &
                    "AND Status = '" & cls00Regional.String_Filter(pStatus) & "' Order By DocuDate,Note "
            End If

            vds21MoveNoteSel = cls00Connection.getDataSet(vSql, vpConnStr)

            If vds21MoveNoteSel.Tables(0).Rows.Count <= 0 Then
                m21MoveNote_Exist = False
            Else
                m21MoveNote_Exist = True
            End If
            vds21MoveNoteSel.Clear()
            vds21MoveNoteSel.Dispose()
        Catch ex As Exception
            MsgBox("<z21Hire.m21MoveNote_Exist> " & ex.Message)
            m21MoveNote_Exist = False
        End Try
    End Function

    Public Function m21ReplaceNote_Exist(ByVal pHireAgmt As String, Optional ByVal pStatus As String = "") As Boolean
        Try
            Dim vSql As String
            Dim vDs21ReplaceNoteSel As New DataSet

            vSql = "SELECT * FROM m21ReplaceNote WHERE HireAgmt = '" & cls00Regional.String_Filter(pHireAgmt) & "' " &
                " Order By DocuDate,Note "

            If pStatus <> "" Then
                vSql = "SELECT * FROM m21ReplaceNote WHERE HireAgmt = '" & cls00Regional.String_Filter(pHireAgmt) & "' " &
                    "AND Status = '" & cls00Regional.String_Filter(pStatus) & "' Order By DocuDate,Note "
            End If

            vDs21ReplaceNoteSel = cls00Connection.getDataSet(vSql, vpConnStr)

            If vDs21ReplaceNoteSel.Tables(0).Rows.Count <= 0 Then
                m21ReplaceNote_Exist = False
            Else
                m21ReplaceNote_Exist = True
            End If
            vDs21ReplaceNoteSel.Clear()
            vDs21ReplaceNoteSel.Dispose()
        Catch ex As Exception
            MsgBox("<z21Hire.m21ReplaceNote_Exist> " & ex.Message)
            m21ReplaceNote_Exist = False
        End Try
    End Function

    Public Function m21ReturnNote_Exist(ByVal pHireAgmt As String, Optional ByVal pStatus As String = "") As Boolean
        Try
            Dim vSql As String
            Dim vDs21ReturnNoteSel As New DataSet

            vSql = "SELECT * FROM m21ReturnNote WHERE HireAgmt = '" & cls00Regional.String_Filter(pHireAgmt) & "' " &
                " Order By DocuDate,Note "

            If pStatus <> "" Then
                vSql = "SELECT * FROM m21ReturnNote WHERE HireAgmt = '" & cls00Regional.String_Filter(pHireAgmt) & "' " &
                    "AND Status = '" & cls00Regional.String_Filter(pStatus) & "' Order By DocuDate,Note "
            End If

            vDs21ReturnNoteSel = cls00Connection.getDataSet(vSql, vpConnStr)

            If vDs21ReturnNoteSel.Tables(0).Rows.Count <= 0 Then
                m21ReturnNote_Exist = False
            Else
                m21ReturnNote_Exist = True
            End If
            vDs21ReturnNoteSel.Clear()
            vDs21ReturnNoteSel.Dispose()
        Catch ex As Exception
            MsgBox("<z21Hire.m21ReturnNote_Exist> " & ex.Message)
            m21ReturnNote_Exist = False
        End Try
    End Function

    Public Function m21DO_Exist(ByVal pHireAgmt As String) As Boolean
        Try
            Dim vSql As String
            Dim vDs21Do As New DataSet

            vSql = "select 1 from m21DeliveryOrder a inner join m21DeliveryOrderDet b on a.DocNo = b.DocNo where b.HireAgmt='" & cls00Regional.String_Filter(pHireAgmt) & "' and A.St='P' "

            vDs21Do = cls00Connection.getDataSet(vSql, vpConnStr)

            If vDs21Do.Tables(0).Rows.Count <= 0 Then
                m21DO_Exist = False
            Else
                m21DO_Exist = True
            End If
            vDs21Do.Clear()
            vDs21Do.Dispose()
        Catch ex As Exception
            MsgBox("<z21Hire.m21DO_Exist> " & ex.Message)
            m21DO_Exist = False
        End Try
    End Function

    Public Function m21RentalItemCode_Exist(ByVal pRentalItemCode As String) As Boolean
        Try
            Dim vSql As String
            Dim vDsTemp As New DataSet

            vSql = "select * from m21RentalItems where Itemcode='" & cls00Regional.String_Filter(pRentalItemCode) & "'"
            vDsTemp = cls00Connection.getDataSet(vSql, vpConnStr)

            If vDsTemp.Tables(0).Rows.Count <= 0 Then
                m21RentalItemCode_Exist = False
            Else
                m21RentalItemCode_Exist = True
            End If
            vDsTemp.Clear()
            vDsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z21Hire.m21RentalItemCode_Exist> " & ex.Message)
            m21RentalItemCode_Exist = False
        End Try
    End Function

    Public Function m21RentalItemid_Exist(ByVal pRentalItemid As String) As Boolean
        Try
            Dim vSql As String
            Dim vDsTemp As New DataSet

            vSql = "select * from m21RentalItems where RentItemID='" & cls00Regional.String_Filter(pRentalItemid) & "'"
            vDsTemp = cls00Connection.getDataSet(vSql, vpConnStr)

            If vDsTemp.Tables(0).Rows.Count <= 0 Then
                m21RentalItemid_Exist = False
            Else
                m21RentalItemid_Exist = True
            End If
            vDsTemp.Clear()
            vDsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z21Hire.m21RentalItemid_Exist> " & ex.Message)
            m21RentalItemid_Exist = False
        End Try
    End Function

    Public Sub SalesUpdateRentalItems(ByVal pDsDetail As DataSet, ByVal pAction As String, ByVal pIndex As Integer)
        Try
            If pAction = "U" Then
                Using dsAsset = cls00Connection.getDataSet("Select * from m09Asset where AssetCode='" & GetDsValue(pDsDetail, "RefType", pIndex) & "'")
                    If RowCount(dsAsset) > 0 Then
                        Dim strSql As String = "Update m21RentalItems set RentableQty=RentableQty-" & GetDsValue(pDsDetail, "Quantity", pIndex) & ",
                                                PostStatus=Case when " & GetDsValue(pDsDetail, "Quantity", pIndex) & ">= ISNULL(RentableQty,0)-ISNULL(RentedQty,0)-ISNULL(ScrapQty,0) then 'S' Else PostStatus End
                                                Where ItemSourceID='" & GetDsValue(dsAsset, "AssetNo") & "'"
                        cls00Connection.UpdateData(strSql)
                    End If
                End Using
            Else
                Using dsAsset = cls00Connection.getDataSet("Select * from m09Asset where AssetCode='" & GetDsValue(pDsDetail, "RefType", pIndex) & "'")
                    If RowCount(dsAsset) > 0 Then
                        Dim strSql As String = "Update m21RentalItems set RentableQty=RentableQty+" & GetDsValue(pDsDetail, "Quantity", pIndex) & ",
                                                PostStatus ='O' Where ItemSourceID='" & GetDsValue(dsAsset, "AssetNo") & "'"
                        cls00Connection.UpdateData(strSql)
                    End If
                End Using
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub SalesUpdateRentalItems_RISV(ByVal pDsDetail As DataSet, ByVal pAction As String, ByVal pIndex As Integer)
        Try
            If pAction = "U" Then
                Using dsRentalItem = cls00Connection.getDataSet("Select * from m21RentalItems where RentItemID='" & GetDsValue(pDsDetail, "RefType", pIndex) & "'")
                    If RowCount(dsRentalItem) > 0 Then

                        Using dsCheckPartialScrap = cls00Connection.getDataSet(" Select * from m02SalesDet A inner Join m02Sales B on A.VoucherNumber = B.VoucherNumber where 
                                                                         A.Reftype = '" & GetDsValue(pDsDetail, "RefType", pIndex) & "' and A.SubCode = 'RISV' and 
                                                                         A.ItemSubCode = 'SOLD WITH BODY/PAPER' and B.PostStatus = 'P' and A.Code <> " &
                                                                         GetDsValue(pDsDetail, "Code", pIndex))
                            If RowCount(dsCheckPartialScrap) = 0 Then

                                Dim strSql As String = "Update m21RentalItems set ScrapQty= isNUll( ScrapQty , 0 )  + " & Format2Value(GetDsValue(pDsDetail, "Quantity", pIndex)) &
                                                       "Where RentItemID='" & GetDsValue(pDsDetail, "RefType", pIndex) & "'"
                                cls00Connection.UpdateData(strSql)
                            End If
                        End Using


                        Dim Status As String = ""

                        Select Case GetDsValue(pDsDetail, "ItemSubCode", pIndex).ToUpper
                            Case "SCRAP"
                                Status = "X"
                            Case "SOLD"
                                Status = "S"
                            Case "SOLD WITH BODY/PAPER"
                                Status = "Y"
                        End Select

                        If Val(GetDsValue(dsRentalItem, "RentableQty")) = 1 Then
                            cls00Connection.UpdateData("Update m21RentalItems set Poststatus='" & Status & "' Where RentItemID='" & GetDsValue(pDsDetail, "RefType", pIndex) & "'")
                        End If

                    End If
                End Using

            Else
                Using dsCheckPartialScrap = cls00Connection.getDataSet(" Select * from m02SalesDet A inner Join m02Sales B on A.VoucherNumber = B.VoucherNumber where 
                                                                         A.Reftype = '" & GetDsValue(pDsDetail, "RefType", pIndex) & "' and A.SubCode = 'RISV' and 
                                                                         A.ItemSubCode = 'SOLD WITH BODY/PAPER' and B.PostStatus = 'P' ")

                    If RowCount(dsCheckPartialScrap) > 0 Then
                        cls00Connection.UpdateData("Update m21RentalItems set Poststatus='Y' Where RentItemID='" & GetDsValue(pDsDetail, "RefType", pIndex) & "'")
                    Else

                        Using dsRentalItem = cls00Connection.getDataSet("Select * from m21RentalItems where RentItemID='" & GetDsValue(pDsDetail, "RefType", pIndex) & "'")
                            If RowCount(dsRentalItem) > 0 Then
                                Dim strSql As String = "Update m21RentalItems set ScrapQty=ScrapQty-" & Format2Value(GetDsValue(pDsDetail, "Quantity", pIndex)) &
                                                       "Where RentItemID='" & GetDsValue(pDsDetail, "RefType", pIndex) & "'"
                                cls00Connection.UpdateData(strSql)

                                cls00Connection.UpdateData("Update m21RentalItems set Poststatus='O' Where RentItemID='" & GetDsValue(pDsDetail, "RefType", pIndex) & "'")

                            End If
                        End Using

                    End If
                End Using
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub RentalItemsRecalculate(ByVal items As String)
        If items = "" Then Exit Sub
        If m21RentalItemid_Exist(items) = False Then Exit Sub
        Dim ds As New DataSet
        Dim RentedQty As Integer, ReturnQty As Integer, tempIN As Integer

        Dim strSql As String = "select sum(isnull(quantity,0)) as qty from m21Hire A,m21HireAssets B
                                where A.hireagmt=B.HireAgmt and (A.status='P' or A.status='C') and B.RentalItemID='" & cls00Regional.String_Filter(items) & "'"
        ds = cls00Connection.getDataSet(strSql, vpConnStr)

        If ds.Tables(0).Rows.Count > 0 Then
            RentedQty = Int(Val(cls00Regional.Nothing_toString(ds.Tables(0).Rows(0)!qty)))
        Else
            RentedQty = 0
        End If

        ds.Clear()

        strSql = "select sum(isnull(quantity,0)) as qty from m21ReturnNote A,m21ReturnAssets B where A.note=B.note and A.status='P' and B.RentalItemID1='" & cls00Regional.String_Filter(items) & "'"
        ds = cls00Connection.getDataSet(strSql, vpConnStr)
        If ds.Tables(0).Rows.Count > 0 Then
            ReturnQty = Int(Val(cls00Regional.Nothing_toString(ds.Tables(0).Rows(0)!qty)))
        Else
            ReturnQty = 0
        End If

        Dim regNo As String = cls00Common.pGetFiledValue("m21Rentalitems", "ItemCode", "RentItemID", items, vpConnStr)

        'Not the same rentalitemid to exclude the same contracts from total RentedQty
        strSql = "select sum(isnull(quantity,0)) as qty from m21Hire A,m21HireAssets B  where  A.hireagmt=B.HireAgmt and (A.status='P' or A.status='C')  and
                  B.tempItemsn='" & cls00Regional.String_Filter(regNo) & "' And B.RentalItemID<>'" & cls00Regional.String_Filter(items) & "'"
        ds = cls00Connection.getDataSet(strSql, vpConnStr)
        If ds.Tables(0).Rows.Count > 0 Then
            tempIN = Int(Val(cls00Regional.Nothing_toString(ds.Tables(0).Rows(0)!qty)))
        Else
            tempIN = 0
        End If

        ds.Clear()

        strSql = " update m21RentalItems set RentedQty=" & Val(RentedQty - ReturnQty + tempIN) & " where RentItemID='" & cls00Regional.String_Filter(items) & "'"
        If cls00Connection.UpdateData(strSql, vpConnStr) = False Then MsgBox("recalculate update m21RentalItems -RentedQty error !")
        ds.Clear()
        ds.Dispose()


        Dim UpStr As String = "select ContactType,custcode,custname,schend,hireagmt,contracttype from m21hire where schend=(select min(A.schend) from m21hire A,m21hireAssets B where A.schend is not null and A.status='P' AND A.HIREAGMT=B.HIREAGMT AND B.RENTALITEMID='" & cls00Regional.String_Filter(items) & "' )"
        Dim DsHire As New DataSet, schend As String
        DsHire = cls00Connection.getDataSet(UpStr, vpConnStr)
        If DsHire.Tables(0).Rows.Count > 0 Then
            If IsDate(cls00Regional.Nothing_toString(DsHire.Tables(0).Rows(0)!schend)) Then
                schend = " Convert(DateTime,'" & CDate(cls00Regional.Nothing_toString(DsHire.Tables(0).Rows(0)!schend)) & "',103) "
            Else
                schend = " null "
            End If
            UpStr = "update m21RentalItems set ContactType='" & cls00Regional.String_Filter(cls00Regional.Nothing_toString(DsHire.Tables(0).Rows(0)!ContactType)) &
                "',custcode='" & cls00Regional.String_Filter(cls00Regional.Nothing_toString(DsHire.Tables(0).Rows(0)!custcode)) &
                "',custname='" & cls00Regional.String_Filter(cls00Regional.Nothing_toString(DsHire.Tables(0).Rows(0)!custname)) &
                 "',contracttype='" & cls00Regional.String_Filter(cls00Regional.Nothing_toString(DsHire.Tables(0).Rows(0)!contracttype)) &
                  "',hireagmt='" & cls00Regional.String_Filter(cls00Regional.Nothing_toString(DsHire.Tables(0).Rows(0)!hireagmt)) &
                "',SchRetnDt=" & schend & " where  RentItemID='" & cls00Regional.String_Filter(items) & "'"
            If cls00Connection.UpdateData(UpStr, vpConnStr) = False Then MsgBox("Reset SchRetnDt error!")
        Else
            UpStr = "update m21RentalItems set ContactType='',custcode='',custname='',contracttype='',hireagmt='',SchRetnDt=null where  RentItemID='" & cls00Regional.String_Filter(items) & "'"
            If cls00Connection.UpdateData(UpStr, vpConnStr) = False Then MsgBox("Reset SchRetnDt error!")
        End If
        DsHire.Clear()
        DsHire.Dispose()
    End Sub


    Public Function DriverId_Exist(ByVal vPerson As String, ByVal vcontract As String) As Boolean
        Dim ds As New DataSet

        DriverId_Exist = False
        Try
            ds = cls00Connection.getDataSet("SELECT * FROM m21RentalContractDriver WHERE PersonID = '" & cls00Regional.String_Filter(vPerson) & "' and RentalContract='" & cls00Regional.String_Filter(vcontract) & "'", vpConnStr)

            If ds.Tables(0).Rows.Count <= 0 Then
                DriverId_Exist = False
            Else
                DriverId_Exist = True
            End If

            ds.Clear()
            ds.Dispose()
        Catch ex As Exception
            MsgBox("<z03Person.DriverId_Exist> " & ex.Message)
        End Try
    End Function

    Public Function Import_From_HireAgmt_2_ReturnNote(ByVal hireagmt As String, ByVal ReturnNote As String, ByVal ReturnOrderCode As Decimal) As Boolean
        Import_From_HireAgmt_2_ReturnNote = False
        If ReturnNote = "" Or hireagmt = "" Then Exit Function
        Try
            Dim ds As New DataSet
            ds = cls00Connection.getDataSet("select * from m21ReturnNote where note='" & cls00Regional.String_Filter(ReturnNote) & "'", vpConnStr)
            If ds.Tables(0).Rows.Count > 0 Then
                If cls00Regional.Nothing_toString(ds.Tables(0).Rows(0)!status) <> "O" Then
                    MsgBox("The Return Note " & ReturnNote & " status not 'O' ,can not import HireAgmt Detail!")
                    Import_From_HireAgmt_2_ReturnNote = True
                    Exit Function
                End If
            Else
                MsgBox("The Return Note " & ReturnNote & " not exist,can not import HireAgmt Detail!")
                Import_From_HireAgmt_2_ReturnNote = True
                Exit Function
            End If
            ds.Clear()
            ds.Dispose()
            If cls00Connection.UpdateData("delete from m21ReturnAssets where note='" & cls00Regional.String_Filter(ReturnNote) & "' ", vpConnStr) = False Then
                MsgBox("delete m21ReturnAssets detail error!")
            End If
            'Dim staffID = cls00Regional.String_Filter(vpStaffId)
            Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT * FROM m21ReturnOrder WHERE Code = " & Format2Value(ReturnOrderCode) & "")
            Dim ImportStr As String = " INSERT INTO m21ReturnAssets (Note,SubNo,AssetCode1,AssetNo1,Brand1,Model1," _
                & "Capacity1,AssetRegNo1,EntryStaff,EntryDate,LastAddEditStaff,LastAddEditDate,Quantity," _
                & "RentalItemID1,FinalOpsSt) "
            ImportStr = ImportStr & " SELECT '" & cls00Regional.String_Filter(ReturnNote) & "',SubNo,AssetCode," _
                & "AssetNo,Brand,Model,Capacity,AssetRegNo,EntryStaff,EntryDate,LastAddEditStaff,LastAddEditDate," _
                & "Quantity,RentalItemID,FinalOpsSt "
            ImportStr = ImportStr & " FROM  m21HireAssets WHERE HIREAGMT='" & cls00Regional.String_Filter(hireagmt) & "' and ISNULL(TypeS,'') <> 'S' AND ISNULL(Source,'') <> 'WEB' "
            If vpMod2143 Then
                ImportStr = ImportStr & " And Code IN (SELECT DISTINCT SourceSql FROM m21ReturnOrderDet WHERE HireAgmt='" & cls00Regional.String_Filter(hireagmt) & "' AND DocNo='" & GetDsValue(dsTmp, "DocNo") & "') "
            End If
            If cls00Connection.UpdateData(ImportStr, vpConnStr) = False Then
                MsgBox("Error Importing Hire Assets to Return Assets !!")
                Exit Function
            Else
                '[/jiancheng] 20131111 ST201311-022
                Dim dsDet As New DataSet
                dsDet = cls00Connection.getDataSet("select AssetRegNo1 from m21ReturnAssets where note='" & cls00Regional.String_Filter(ReturnNote) & "'")
                If RowCount(dsDet) > 0 Then
                    Dim itemSN As String = GetDsValue(dsDet, "AssetRegNo1")
                    If RowCount(dsDet) > 1 Then
                        For i = 1 To RowCount(dsDet) - 1
                            itemSN = itemSN & "," & GetDsValue(dsDet, "AssetRegNo1", i)
                        Next
                    End If
                    cls00Connection.UpdateData("update m21ReturnNote set ItemSN='" & cls00Regional.String_Filter(itemSN) & "' where Note='" & cls00Regional.String_Filter(ReturnNote) & "'")
                End If
                '[jiancheng/] 20131111 ST201311-022
                Import_From_HireAgmt_2_ReturnNote = True
            End If
            dsTmp.Clear()
            dsTmp.Dispose()
        Catch ex As Exception
            MsgBox("<z21Hire.Import_From_HireAgmt_2_ReturnNote> " & ex.Message)
        End Try
    End Function

    Public Function m21BillSchedule_Sales_RentalContract_UpdateReverse(ByVal pDsHeader As DataSet, ByVal pAction As String, ByVal prompt As Boolean) As Boolean
        Try
            m21BillSchedule_Sales_RentalContract_UpdateReverse = False
            '************************************************************st201111-000085 1828 17112011
            Dim ds As New DataSet
            ds = cls00Connection.getDataSet("select * from m02salesDet where vouchernumber='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "Vouchernumber")) & "' and SubCode='HIRE'")
            If RowCount(ds) <= 0 Then m21BillSchedule_Sales_RentalContract_UpdateReverse = True : Exit Function
            ds.Clear()
            If pAction = "R" Then
                If GetDsValue(pDsHeader, "LastBillHireNo") = "SYSTEM" And GetDsValue(pDsHeader, "ReferenceYour") <> "" Then
                    ds = cls00Connection.getDataSet("select * from m02sales where poststatus='P' and ReferenceYour='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "ReferenceYour")) & "' ")
                    If RowCount(ds) > 1 Then
                        If prompt = True Then MsgBox("This Sales Invoice can not Reverse ! There are " & RowCount(ds) & " Invoices !", MsgBoxStyle.Critical)
                        Exit Function
                    ElseIf RowCount(ds) = 1 Then
                        'Don't do anything
                    End If
                End If
            End If
            If GetDsValue(pDsHeader, "ReferenceYour") <> "" Then
                Select Case pAction
                    Case "R"
                        Dim dsRc As New DataSet
                        dsRc = cls00Connection.getDataSet("select LastBillNo from m21Hire where HireAgmt='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "ReferenceYour")) & "'")
                        If RowCount(dsRc) > 0 And GetDsValue(dsRc, "LastBillNo") = GetDsValue(pDsHeader, "Vouchernumber") Then
                            Dim dsSinv As New DataSet
                            dsSinv = cls00Connection.getDataSet("select SalesDate,vouchernumber,BiLLHireFm,BiLLHireTo from m02sales where vouchernumber='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "LastBillHireNo")) & "'")
                            Dim BillHireFm As String = " NULL ", BillHireTo As String = " NULL "

                            If RowCount(dsSinv) > 0 Then
                                If IsDate(dsSinv.Tables(0).Rows(0)!BiLLHireFm) Then
                                    BillHireFm = " Convert(datetime,'" & GetDsValue(dsSinv, "BiLLHireFm") & "',103) "
                                End If
                                If IsDate(dsSinv.Tables(0).Rows(0)!BiLLHireTo) Then
                                    BillHireTo = " Convert(datetime,'" & GetDsValue(dsSinv, "BiLLHireTo") & "',103) "
                                End If
                            End If
                            If RowCount(dsSinv) > 0 And GetDsValue(pDsHeader, "LastBillHireNo") <> "" Then
                                cls00Connection.UpdateData("update m21Hire set NextBillTo=null,LastBillDate=convert(datetime,'" & GetDsValue(dsSinv, "SalesDate") & "',103),LastBillFrom=" & BillHireFm & ",LastBillTo=" & BillHireTo & ",LastBillNo='" & cls00Regional.String_Filter(GetDsValue(dsSinv, "vouchernumber")) & "' where HireAgmt='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "ReferenceYour")) & "'")
                            Else
                                cls00Connection.UpdateData("update m21Hire set NextBillTo=null,LastBillDate=null,LastBillFrom=null,LastBillTo=null,LastBillNo=null where HireAgmt='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "ReferenceYour")) & "'")
                            End If
                            dsSinv.Clear() : dsSinv.Dispose()
                        End If
                        dsRc.Clear() : dsRc.Dispose()
                    Case "U"
                        cls00Connection.UpdateData("update m21Hire set LastBillDate=convert(datetime,'" & GetDsValue(pDsHeader, "SalesDate") & "',103),LastBillFrom=convert(datetime,'" & GetDsValue(pDsHeader, "BiLLHireFm") & "',103),LastBillTo=convert(datetime,'" & GetDsValue(pDsHeader, "BiLLHireTo") & "',103),LastBillNo='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "vouchernumber")) & "' where HireAgmt='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "ReferenceYour")) & "'")
                End Select
                m21BillSchedule_Sales_RentalContract_UpdateReverse = True
            End If
            '************************************************************
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function m21BillSchedule_Sales_RentalContract_UpdateReverse_ConsolidateByCustomer(ByVal pDsHeader As DataSet, ByVal pAction As String, ByVal prompt As Boolean) As Boolean
        Try
            m21BillSchedule_Sales_RentalContract_UpdateReverse_ConsolidateByCustomer = False

            Dim ds As New DataSet
            ds = cls00Connection.getDataSet("select * from m02salesDet where vouchernumber='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "Vouchernumber")) & "' and SubCode='HIRE'")
            If RowCount(ds) <= 0 Then m21BillSchedule_Sales_RentalContract_UpdateReverse_ConsolidateByCustomer = True : Exit Function
            ds.Clear()

            Dim dsTmp As DataSet = cls00Connection.getDataSet("select * from m02salesDet where vouchernumber='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "Vouchernumber")) & "' and SubCode='HIRE'")
            For i = 0 To RowCount(dsTmp) - 1
                If pAction = "R" Then
                    If GetDsValue(pDsHeader, "LastBillHireNo") = "SYSTEM" And GetDsValue(dsTmp, "MainRefCode", i) <> "" Then
                        ds = cls00Connection.getDataSet("select * from m02sales A LEFT OUTER JOIN m02salesDet B ON A.VoucherNumber=B.VoucherNumber where A.poststatus='P' and B.MainRefCode='" & cls00Regional.String_Filter(GetDsValue(dsTmp, "MainRefCode", i)) & "' ")
                        If RowCount(ds) > 1 Then
                            If prompt = True Then MsgBox("This Sales Invoice can not Reverse ! There are " & RowCount(ds) & " Invoices !", MsgBoxStyle.Critical)
                            Exit Function
                        ElseIf RowCount(ds) = 1 Then
                            'Don't do anything
                        End If
                    End If
                End If
                If GetDsValue(dsTmp, "MainRefCode", i) <> "" Then
                    Select Case pAction
                        Case "R"
                            Dim dsRc As New DataSet
                            dsRc = cls00Connection.getDataSet("select LastBillNo from m21Hire where HireAgmt='" & cls00Regional.String_Filter(GetDsValue(dsTmp, "MainRefCode", i)) & "'")
                            If RowCount(dsRc) > 0 And GetDsValue(dsRc, "LastBillNo") = GetDsValue(pDsHeader, "Vouchernumber") Then
                                Dim dsSinv As New DataSet
                                dsSinv = cls00Connection.getDataSet("select SalesDate,vouchernumber,BiLLHireFm,BiLLHireTo from m02sales where vouchernumber='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "LastBillHireNo")) & "'")
                                Dim BillHireFm As String = " NULL ", BillHireTo As String = " NULL "

                                If RowCount(dsSinv) > 0 Then
                                    If IsDate(dsSinv.Tables(0).Rows(0)!BiLLHireFm) Then
                                        BillHireFm = " Convert(datetime,'" & GetDsValue(dsSinv, "BiLLHireFm") & "',103) "
                                    End If
                                    If IsDate(dsSinv.Tables(0).Rows(0)!BiLLHireTo) Then
                                        BillHireTo = " Convert(datetime,'" & GetDsValue(dsSinv, "BiLLHireTo") & "',103) "
                                    End If
                                End If
                                If RowCount(dsSinv) > 0 And GetDsValue(pDsHeader, "LastBillHireNo") <> "" Then
                                    cls00Connection.UpdateData("update m21Hire set NextBillTo=null,LastBillDate=convert(datetime,'" & GetDsValue(dsSinv, "SalesDate") & "',103),LastBillFrom=" & BillHireFm & ",LastBillTo=" & BillHireTo & ",LastBillNo='" & cls00Regional.String_Filter(GetDsValue(dsSinv, "vouchernumber")) & "' where HireAgmt='" & cls00Regional.String_Filter(GetDsValue(dsTmp, "MainRefCode", i)) & "'")
                                Else
                                    cls00Connection.UpdateData("update m21Hire set NextBillTo=null,LastBillDate=null,LastBillFrom=null,LastBillTo=null,LastBillNo=null where HireAgmt='" & cls00Regional.String_Filter(GetDsValue(dsTmp, "MainRefCode", i)) & "'")
                                End If
                                dsSinv.Clear() : dsSinv.Dispose()
                            End If
                            dsRc.Clear() : dsRc.Dispose()
                        Case "U"
                            cls00Connection.UpdateData("update m21Hire set LastBillDate=convert(datetime,'" & GetDsValue(pDsHeader, "SalesDate") & "',103),LastBillFrom=convert(datetime,'" & GetDsValue(pDsHeader, "BiLLHireFm") & "',103),LastBillTo=convert(datetime,'" & GetDsValue(pDsHeader, "BiLLHireTo") & "',103),LastBillNo='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "vouchernumber")) & "' where HireAgmt='" & cls00Regional.String_Filter(GetDsValue(dsTmp, "MainRefCode", i)) & "'")
                    End Select
                    m21BillSchedule_Sales_RentalContract_UpdateReverse_ConsolidateByCustomer = True
                End If
            Next
            dsTmp.Clear()
            dsTmp.Dispose()

        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Sub m21Rental_SetLastInvoiceInfo(ByVal pHireAgmt As String)
        Try
            Dim dsTmp As DataSet
            If cls21Hire.isConsolidateInvoiceInvoiceBy = True Then
                dsTmp = cls00Connection.getDataSet("SELECT Top 1 A.SalesDate, A.VoucherNumber FROM m02Sales A LEFT OUTER JOIN m02SalesDet B ON A.VoucherNumber=B.VoucherNumber " &
                                                   "WHERE B.MainRefCode='" & cls00Regional.String_Filter(pHireAgmt) & "' And A.PostStatus='P' Order By A.SalesDate Desc, A.Code Desc")
            Else
                dsTmp = cls00Connection.getDataSet("SELECT Top 1 SalesDate, VoucherNumber FROM m02Sales WHERE ReferenceYour='" & cls00Regional.String_Filter(pHireAgmt) & "' And PostStatus='P' Order By SalesDate Desc, Code Desc")
            End If

            Dim SalesDate As String = "NULL", VoucherNumber As String = ""
            Dim RentFrom As String = "NULL", RentTo As String = "NULL", NextBillTo As String = "NULL"
            If RowCount(dsTmp) > 0 Then
                VoucherNumber = GetDsValue(dsTmp, "VoucherNumber")
                SalesDate = GetDsValue(dsTmp, "SalesDate")
                If IsDate(SalesDate) Then
                    SalesDate = "CONVERT(DATE, '" & CDate(SalesDate).ToString("dd/MM/yyyy") & "', 103)"
                Else
                    SalesDate = "NULL"
                End If

                dsTmp.Clear()
                dsTmp = cls00Connection.getDataSet("SELECT B.RentFrom, B.RentTo, B.NextBillTo FROM m21BillSchedule A Inner Join m21BillScheduleDet B On A.BillSchedule=B.BillSchedule " &
                                                   "WHERE B.SalesNo='" & cls00Regional.String_Filter(VoucherNumber) & "' And B.HireAgmt='" & cls00Regional.String_Filter(pHireAgmt) & "' " &
                                                   "And A.Status='P' and isnull(B.SubCode, '') <> 'DIST'")
                If RowCount(dsTmp) > 0 Then
                    RentFrom = GetDsValue(dsTmp, "RentFrom")
                    If IsDate(RentFrom) Then
                        RentFrom = "CONVERT(DATE, '" & CDate(RentFrom).ToString("dd/MM/yyyy") & "', 103)"
                    Else
                        RentFrom = "NULL"
                    End If

                    RentTo = GetDsValue(dsTmp, "RentTo")
                    If IsDate(RentTo) Then
                        RentTo = "CONVERT(DATE, '" & CDate(RentTo).ToString("dd/MM/yyyy") & "', 103)"
                    Else
                        RentTo = "NULL"
                    End If

                    NextBillTo = GetDsValue(dsTmp, "NextBillTo")
                    If IsDate(NextBillTo) Then
                        NextBillTo = "CONVERT(DATE, '" & CDate(NextBillTo).ToString("dd/MM/yyyy") & "', 103)"
                    Else
                        NextBillTo = "NULL"
                    End If

                End If

            End If


            cls00Connection.UpdateData("UPDATE m21Hire SET LastBillNo='" & cls00Regional.String_Filter(VoucherNumber) & "', LastBillDate=" & SalesDate & ", " &
                                           "LastBillFrom=" & RentFrom & ", LastBillTo=" & RentTo & ", NextBillTo=" & NextBillTo & " WHERE HireAgmt='" & cls00Regional.String_Filter(pHireAgmt) & "'")

            dsTmp.Clear()
            dsTmp.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

#Region "COSTTYPE UPDATE"

    Public Sub m21CostType_APIN(ByVal vDsHeader As DataSet, ByVal vDsDetail As DataSet, ByVal Action As String, ByVal i As Integer)
        If RowCount(vDsHeader) <= 0 Then Exit Sub
        If RowCount(vDsDetail) <= 0 Then Exit Sub
        If Not (Action = "U" Or Action = "R") Then Exit Sub
        Try
            Select Case Action
                Case "U"
                    Dim intSqlCode As Integer = cls00Common.InitSqlCode("m21CostType ", "CostType", "EntryStaff", vpStaffId, vpConnStr)
                    If intSqlCode = 0 Then Exit Sub

                    Dim strSql As String = "UPDATE m21CostType set " &
                                          "TransID=@txtTransID, " &
                                          "Type=@txtType, " &
                                          "CostType=@txtCostType, " &
                                          "LedgerCode=@txtLedgerCode, " &
                                          "TransDate=@mskTransDate, " &
                                          "CalPeriod=@txtCalPeriod, " &
                                          "ContactCode=@txtContactCode, " &
                                          "CostTypeDesc=@txtDescription, " &
                                          "Comment=@txtComment, " &
                                          "CostValue=@txtCostValue, " &
                                          "ItemID=@txtItemID, " &
                                          "ItemSNo=@txtItemSNo, " &
                                          "ContactType=@txtContactType, " &
                                          "ContactName=@txtContactName, " &
                                          "Source=@txtSource, " &
                                          "DocType=@txtDocType, " &
                                          "Status=@txtStatus, " &
                                          "AddRef=@txtAddRef, " &
                                          "SourceSqlID=@txtSourceSqlID, " &
                                          "TransRef=@txtTransRef, " &
                                          "RefComments=@txtRefComments, " &
                                          "EntryStaff=@txtEntryStaff   , " &
                                          "EntryDate=@txtEntryDate   , " &
                                          "LastAddEditStaff=@txtLastAddEditStaff  , " &
                                          "LastAddEditDate=@txtLastAddEditDate  " &
                                          "WHERE Code =@Code "


                    'Establish Connection
                    Dim conn As New SqlConnection(vpConnStr)
                    conn.Open()

                    ' Create SQL Command
                    Dim cmdSql As SqlCommand = conn.CreateCommand()
                    cmdSql.CommandText = strSql

                    ' Add Command Parameters 
                    cmdSql.Parameters.Add(New SqlParameter("@txtTransID", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtType", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtCostType", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtLedgerCode", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@mskTransDate", SqlDbType.DateTime))
                    cmdSql.Parameters.Add(New SqlParameter("@txtCalPeriod", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtContactCode", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtDescription", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtComment", SqlDbType.NVarChar)).Value = GetDsValue(vDsDetail, "Comments", i)
                    cmdSql.Parameters.Add(New SqlParameter("@txtCostValue", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtItemID", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtItemSNo", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtContactType", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtContactName", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtSource", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtDocType", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtStatus", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtTransRef", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtAddRef", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtSourceSqlID", SqlDbType.Decimal))
                    cmdSql.Parameters.Add(New SqlParameter("@txtEntryStaff", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtEntryDate", SqlDbType.DateTime))
                    cmdSql.Parameters.Add(New SqlParameter("@txtLastAddEditStaff", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtLastAddEditDate", SqlDbType.DateTime))
                    cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal))

                    cmdSql.Parameters.Add(New SqlParameter("@txtRefComments", SqlDbType.NVarChar)).Value = cls00Regional.String_Filter(GetDsValue(vDsDetail, "Comments", i))

                    ' Set Parameter Values
                    cmdSql.Parameters("@txtTransID").Value = cls00DocControl.DocControl_Add("COST", 6, GetDsValue(vDsHeader, "CalendarPeriod"))
                    cmdSql.Parameters("@txtType").Value = "RENTITEM"
                    cmdSql.Parameters("@txtCostType").Value = GetDsValue(vDsDetail, "ITEMCODE", i)
                    cmdSql.Parameters("@txtLedgerCode").Value = GetDsValue(vDsDetail, "LEDGERCODE", i)
                    cmdSql.Parameters("@mskTransDate").Value = IIf(IsDate(GetDsValue(vDsHeader, "SALESDATE")), CDate(GetDsValue(vDsHeader, "SALESDATE")), DBNull.Value)
                    cmdSql.Parameters("@txtCalPeriod").Value = GetDsValue(vDsHeader, "CalendarPeriod")
                    cmdSql.Parameters("@txtContactCode").Value = GetDsValue(vDsHeader, "CUSTCODE")
                    cmdSql.Parameters("@txtDescription").Value = GetDsValue(vDsDetail, "DESCRIPTION", i)
                    cmdSql.Parameters("@txtCostValue").Value = Val(GetDsValue(vDsDetail, "VALUEBASE", i))
                    cmdSql.Parameters("@txtItemID").Value = GetDsValue(vDsDetail, "REFTYPE", i)
                    cmdSql.Parameters("@txtItemSNo").Value = GetDsValue(vDsDetail, "COSTCODE", i)
                    cmdSql.Parameters("@txtContactType").Value = GetDsValue(vDsHeader, "CONTACTTYPE")
                    cmdSql.Parameters("@txtContactName").Value = GetDsValue(vDsHeader, "CUSTNAME")
                    cmdSql.Parameters("@txtSource").Value = "ZACC"
                    cmdSql.Parameters("@txtDocType").Value = "APIN"
                    cmdSql.Parameters("@txtStatus").Value = "P"
                    cmdSql.Parameters("@txtTransRef").Value = GetDsValue(vDsHeader, "VOUCHERNUMBER")
                    cmdSql.Parameters("@txtAddRef").Value = GetDsValue(vDsHeader, "REFERENCEYOUR")
                    cmdSql.Parameters("@txtSourceSqlID").Value = Val(GetDsValue(vDsDetail, "code", i))
                    cmdSql.Parameters("@txtEntryStaff").Value = vpStaffId
                    cmdSql.Parameters("@txtEntryDate").Value = Now
                    cmdSql.Parameters("@txtLastAddEditStaff").Value = vpStaffId
                    cmdSql.Parameters("@txtLastAddEditDate").Value = Now
                    cmdSql.Parameters("@Code").Value = intSqlCode
                    ' Execute Query
                    cmdSql.ExecuteNonQuery()
                    ' Close Connection 
                    If (conn.State = ConnectionState.Open) Then
                        conn.Close()
                    End If
                Case "R"
                    cls00Connection.UpdateData("DELETE FROM m21CostType WHERE TransRef='" & cls00Regional.String_Filter(GetDsValue(vDsHeader, "VOUCHERNUMBER")) & "' AND Source='ZACC' AND DocType='APIN'")
            End Select

        Catch ex As Exception
            MsgBox("<f21CostTypeEdit.pAddRecord> " & ex.Message)
        End Try
    End Sub

    Public Sub m21CostType_ASAC(ByVal vDsHeader As DataSet, ByVal vDsDetail As DataSet, ByVal Action As String, ByVal i As Integer)
        If RowCount(vDsHeader) <= 0 Then Exit Sub
        If RowCount(vDsDetail) <= 0 Then Exit Sub
        If Not (Action = "U" Or Action = "R") Then Exit Sub
        Try
            Select Case Action
                Case "U"
                    Dim intSqlCode As Integer = cls00Common.InitSqlCode("m21CostType ", "CostType", "EntryStaff", vpStaffId, vpConnStr)
                    If intSqlCode = 0 Then Exit Sub

                    Dim strSql As String = "UPDATE m21CostType set " &
                                          "TransID=@txtTransID, " &
                                          "Type=@txtType, " &
                                          "CostType=@txtCostType, " &
                                          "LedgerCode=@txtLedgerCode, " &
                                          "TransDate=@mskTransDate, " &
                                          "CalPeriod=@txtCalPeriod, " &
                                          "ContactCode=@txtContactCode, " &
                                          "CostTypeDesc=@txtDescription, " &
                                          "Comment=@txtComment, " &
                                          "CostValue=@txtCostValue, " &
                                          "ItemID=@txtItemID, " &
                                          "ItemSNo=@txtItemSNo, " &
                                          "ContactType=@txtContactType, " &
                                          "ContactName=@txtContactName, " &
                                          "Source=@txtSource, " &
                                          "DocType=@txtDocType, " &
                                          "Status=@txtStatus, " &
                                          "AddRef=@txtAddRef, " &
                                          "SourceSqlID=@txtSourceSqlID, " &
                                          "AssetID=@txtAssetID, " &
                                          "TransRef=@txtTransRef, " &
                                          "RefComments=@txtRefComments, " &
                                          "EntryStaff=@txtEntryStaff   , " &
                                          "EntryDate=@txtEntryDate   , " &
                                          "LastAddEditStaff=@txtLastAddEditStaff  , " &
                                          "LastAddEditDate=@txtLastAddEditDate  " &
                                          "WHERE Code =@Code "


                    'Establish Connection
                    Dim conn As New SqlConnection(vpConnStr)
                    conn.Open()

                    ' Create SQL Command
                    Dim cmdSql As SqlCommand = conn.CreateCommand()
                    cmdSql.CommandText = strSql

                    ' Add Command Parameters 
                    cmdSql.Parameters.Add(New SqlParameter("@txtTransID", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtType", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtCostType", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtLedgerCode", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@mskTransDate", SqlDbType.DateTime))
                    cmdSql.Parameters.Add(New SqlParameter("@txtCalPeriod", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtContactCode", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtDescription", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtComment", SqlDbType.NVarChar)).Value = GetDsValue(vDsDetail, "Comments", i)
                    cmdSql.Parameters.Add(New SqlParameter("@txtCostValue", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtItemID", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtItemSNo", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtContactType", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtContactName", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtSource", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtDocType", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtStatus", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtTransRef", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtAddRef", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtSourceSqlID", SqlDbType.Decimal))
                    cmdSql.Parameters.Add(New SqlParameter("@txtAssetID", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtEntryStaff", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtEntryDate", SqlDbType.DateTime))
                    cmdSql.Parameters.Add(New SqlParameter("@txtLastAddEditStaff", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtLastAddEditDate", SqlDbType.DateTime))
                    cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal))
                    cmdSql.Parameters.Add(New SqlParameter("@txtRefComments", SqlDbType.NVarChar)).Value = cls00Regional.String_Filter(GetDsValue(vDsDetail, "Comments", i))

                    ' Set Parameter Values
                    cmdSql.Parameters("@txtTransID").Value = cls00DocControl.DocControl_Add("COST", 6, GetDsValue(vDsHeader, "CalendarPeriod"))
                    cmdSql.Parameters("@txtType").Value = "RENTITEM"
                    cmdSql.Parameters("@txtCostType").Value = GetDsValue(vDsDetail, "ITEMCODE", i)
                    cmdSql.Parameters("@txtLedgerCode").Value = GetDsValue(vDsDetail, "LEDGERCODE", i)
                    cmdSql.Parameters("@mskTransDate").Value = IIf(IsDate(GetDsValue(vDsHeader, "SALESDATE")), CDate(GetDsValue(vDsHeader, "SALESDATE")), DBNull.Value)
                    cmdSql.Parameters("@txtCalPeriod").Value = GetDsValue(vDsHeader, "CalendarPeriod")
                    cmdSql.Parameters("@txtContactCode").Value = GetDsValue(vDsHeader, "CUSTCODE")
                    cmdSql.Parameters("@txtDescription").Value = GetDsValue(vDsDetail, "DESCRIPTION", i)
                    cmdSql.Parameters("@txtCostValue").Value = Val(GetDsValue(vDsDetail, "VALUEBASE", i))

                    Dim RentItemID As String = "", AssetNo As String = "", ItemSNo As String = ""
                    AssetNo = cls00Common.pGetFiledValue("m09Asset", "AssetNo", "AssetCode", GetDsValue(vDsDetail, "REFTYPE", i), vpConnStr)
                    RentItemID = cls00Common.pGetFiledValue("m21RentalItems", "RentItemID", "ItemSourceID", AssetNo, vpConnStr)
                    ItemSNo = cls00Common.pGetFiledValue("m21RentalItems", "ItemSNo", "RentItemID", RentItemID, vpConnStr)
                    cmdSql.Parameters("@txtItemID").Value = RentItemID
                    cmdSql.Parameters("@txtItemSNo").Value = ItemSNo

                    cmdSql.Parameters("@txtContactType").Value = GetDsValue(vDsHeader, "CONTACTTYPE")
                    cmdSql.Parameters("@txtContactName").Value = GetDsValue(vDsHeader, "CUSTNAME")
                    cmdSql.Parameters("@txtSource").Value = "ASAC"
                    cmdSql.Parameters("@txtDocType").Value = "APIN"
                    cmdSql.Parameters("@txtStatus").Value = "P"
                    cmdSql.Parameters("@txtTransRef").Value = GetDsValue(vDsHeader, "VOUCHERNUMBER")
                    cmdSql.Parameters("@txtAddRef").Value = GetDsValue(vDsHeader, "REFERENCEYOUR")
                    cmdSql.Parameters("@txtAssetID").Value = AssetNo
                    cmdSql.Parameters("@txtSourceSqlID").Value = Val(GetDsValue(vDsDetail, "code", i))
                    cmdSql.Parameters("@txtEntryStaff").Value = vpStaffId
                    cmdSql.Parameters("@txtEntryDate").Value = Now
                    cmdSql.Parameters("@txtLastAddEditStaff").Value = vpStaffId
                    cmdSql.Parameters("@txtLastAddEditDate").Value = Now
                    cmdSql.Parameters("@Code").Value = intSqlCode
                    ' Execute Query
                    cmdSql.ExecuteNonQuery()
                    ' Close Connection 
                    If (conn.State = ConnectionState.Open) Then
                        conn.Close()
                    End If
                Case "R"
                    cls00Connection.UpdateData("DELETE FROM m21CostType WHERE TransRef='" & cls00Regional.String_Filter(GetDsValue(vDsHeader, "VOUCHERNUMBER")) & "' AND Source='ASAC' AND DocType='APIN'")
            End Select

        Catch ex As Exception
            MsgBox("<f21CostTypeEdit.pAddRecord> " & ex.Message)
        End Try
    End Sub

    Public Sub m21CostType_ARIN(ByVal vDsHeader As DataSet, ByVal vDsDetail As DataSet, ByVal Action As String, ByVal i As Integer, ByVal vSource As String, ByVal vDocType As String)
        If RowCount(vDsHeader) <= 0 Then Exit Sub
        If RowCount(vDsDetail) <= 0 Then Exit Sub
        If Not (Action = "U" Or Action = "R") Then Exit Sub
        If vSource = "ZWBD" Then
            Dim dsTmp As DataSet = cls00Connection.getDataSetZW("SELECT * FROM hpbveh01 WHERE BLOCKNO=N'" & GetDsValue(vDsDetail, "RefType", i) & "' AND RentalItemID=N'" & GetDsValue(vDsDetail, "CostCode", i) & "' AND SourceFrom='HIRE' ")
            If GSBlockLinkWithRental = False Then Exit Sub
            If RowCount(dsTmp) <= 0 Then Exit Sub
            dsTmp.Clear()
            dsTmp.Dispose()
        End If

        Try
            Select Case Action
                Case "U"
                    Dim intSqlCode As Integer = cls00Common.InitSqlCode("m21CostType ", "CostType", "EntryStaff", vpStaffId, vpConnStr)
                    If intSqlCode = 0 Then Exit Sub

                    Dim strSql As String = "UPDATE m21CostType set " &
                                          "TransID=@txtTransID, " &
                                          "Type=@txtType, " &
                                          "CostType=@txtCostType, " &
                                          "AssetID=@txtAssetID, " &
                                          "LedgerCode=@txtLedgerCode, " &
                                          "TransDate=@mskTransDate, " &
                                          "CalPeriod=@txtCalPeriod, " &
                                          "ContactCode=@txtContactCode, " &
                                          "CostTypeDesc=@txtDescription, " &
                                          "Comment=@txtComment, " &
                                          "CostValue=@txtCostValue, " &
                                          "ItemID=@txtItemID, " &
                                          "ItemSNo=@txtItemSNo, " &
                                          "ContactType=@txtContactType, " &
                                          "ContactName=@txtContactName, " &
                                          "Source=@txtSource, " &
                                          "DocType=@txtDocType, " &
                                          "Status=@txtStatus, " &
                                          "AddRef=@txtAddRef, " &
                                          "SourceSqlID=@txtSourceSqlID, " &
                                          "TransRef=@txtTransRef, " &
                                          "RefComments=@txtRefComments, " &
                                          "EntryStaff=@txtEntryStaff   , " &
                                          "EntryDate=@txtEntryDate   , " &
                                          "LastAddEditStaff=@txtLastAddEditStaff  , " &
                                          "LastAddEditDate=@txtLastAddEditDate  " &
                                          "WHERE Code =@Code "


                    'Establish Connection
                    Dim conn As New SqlConnection(vpConnStr)
                    conn.Open()

                    ' Create SQL Command
                    Dim cmdSql As SqlCommand = conn.CreateCommand()
                    cmdSql.CommandText = strSql

                    ' Add Command Parameters 
                    cmdSql.Parameters.Add(New SqlParameter("@txtTransID", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtType", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtCostType", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtAssetID", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtLedgerCode", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@mskTransDate", SqlDbType.DateTime))
                    cmdSql.Parameters.Add(New SqlParameter("@txtCalPeriod", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtContactCode", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtDescription", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtComment", SqlDbType.NVarChar)).Value = GetDsValue(vDsDetail, "Comments", i)
                    cmdSql.Parameters.Add(New SqlParameter("@txtCostValue", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtItemID", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtItemSNo", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtContactType", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtContactName", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtSource", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtDocType", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtStatus", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtTransRef", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtAddRef", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtSourceSqlID", SqlDbType.Decimal))
                    cmdSql.Parameters.Add(New SqlParameter("@txtEntryStaff", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtEntryDate", SqlDbType.DateTime))
                    cmdSql.Parameters.Add(New SqlParameter("@txtLastAddEditStaff", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtLastAddEditDate", SqlDbType.DateTime))
                    cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal))

                    cmdSql.Parameters.Add(New SqlParameter("@txtRefComments", SqlDbType.NVarChar)).Value = cls00Regional.String_Filter(GetDsValue(vDsDetail, "Comments", i))

                    Dim ItemSNo As String = "", AssetID As String = "", TransDate As String = "", CustCode As String = "", CustName As String = "", ReferenceYour As String = "", ItemID As String = ""
                    If GSBlockLinkWithRental Then
                        ItemSNo = cls00Common.pGetFiledValue("m21RentalItems", "ItemSNo", "RentItemID", GetDsValue(vDsDetail, "COSTCODE", i), vpConnStr)
                        AssetID = cls00Common.pGetFiledValue("m21RentalItems", "ItemSourceID", "RentItemID", GetDsValue(vDsDetail, "COSTCODE", i), vpConnStr)
                    Else
                        ItemSNo = GetDsValue(vDsDetail, "COSTCODE", i)
                    End If
                    Dim costVal As Decimal = 0
                    If vDocType = "APIN" Then
                        TransDate = CDate(GetDsValue(vDsHeader, "PaymentDate"))
                        CustCode = GetDsValue(vDsHeader, "CustomerCode")
                        CustName = GetDsValue(vDsHeader, "PaymentTo")
                        ReferenceYour = ""
                        ItemID = GetDsValue(vDsDetail, "CostCode", i)
                        Using dsBlock = cls00Connection.getDataSetZW("Select Ins_Amt,RentalItemID From hpbveh01 where BlockNo='" & GetDsValue(vDsDetail, "REFTYPE", i) & "' ")
                            If RowCount(dsBlock) > 0 Then
                                Dim monthlyInstallment As Decimal = dsBlock.Tables(0).Compute("sum(Ins_Amt)", "")
                                Dim itemMthlyInstallment As Decimal = dsBlock.Tables(0).Compute("sum(Ins_Amt)", "RentalItemID='" & ItemID & "'")
                                costVal = CDec(GetDsValue(vDsDetail, "r78_ipd", i)) / monthlyInstallment * itemMthlyInstallment
                            End If
                        End Using
                    Else
                        TransDate = CDate(GetDsValue(vDsHeader, "SALESDATE"))
                        CustCode = GetDsValue(vDsHeader, "CUSTCODE")
                        CustName = GetDsValue(vDsHeader, "CUSTNAME")
                        ReferenceYour = GetDsValue(vDsHeader, "REFERENCEYOUR")
                        ItemID = GetDsValue(vDsDetail, "REFTYPE", i)
                        costVal = Val(GetDsValue(vDsDetail, "VALUEBASE", i))
                    End If

                    ' Set Parameter Values
                    cmdSql.Parameters("@txtTransID").Value = cls00DocControl.DocControl_Add("COST", 6, GetDsValue(vDsHeader, "CalendarPeriod"))
                    cmdSql.Parameters("@txtType").Value = "RENTITEM"
                    cmdSql.Parameters("@txtCostType").Value = IIf(vSource <> "ZACC", GSCostTypeInterest, GetDsValue(vDsDetail, "ITEMCODE", i))
                    cmdSql.Parameters("@txtLedgerCode").Value = GetDsValue(vDsDetail, "LEDGERCODE", i)
                    cmdSql.Parameters("@mskTransDate").Value = IIf(IsDate(TransDate), CDate(TransDate), DBNull.Value)
                    cmdSql.Parameters("@txtCalPeriod").Value = GetDsValue(vDsHeader, "CalendarPeriod")
                    cmdSql.Parameters("@txtContactCode").Value = CustCode
                    cmdSql.Parameters("@txtDescription").Value = GetDsValue(vDsDetail, "DESCRIPTION", i)
                    cmdSql.Parameters("@txtCostValue").Value = costVal
                    cmdSql.Parameters("@txtItemID").Value = ItemID
                    cmdSql.Parameters("@txtItemSNo").Value = ItemSNo
                    cmdSql.Parameters("@txtContactType").Value = GetDsValue(vDsHeader, "CONTACTTYPE")
                    cmdSql.Parameters("@txtAssetID").Value = AssetID
                    cmdSql.Parameters("@txtContactName").Value = CustName
                    cmdSql.Parameters("@txtSource").Value = vSource
                    cmdSql.Parameters("@txtDocType").Value = vDocType
                    cmdSql.Parameters("@txtStatus").Value = "P"
                    cmdSql.Parameters("@txtTransRef").Value = GetDsValue(vDsHeader, "VOUCHERNUMBER")
                    cmdSql.Parameters("@txtAddRef").Value = ReferenceYour
                    cmdSql.Parameters("@txtSourceSqlID").Value = Val(GetDsValue(vDsDetail, "code", i))
                    cmdSql.Parameters("@txtEntryStaff").Value = vpStaffId
                    cmdSql.Parameters("@txtEntryDate").Value = Now
                    cmdSql.Parameters("@txtLastAddEditStaff").Value = vpStaffId
                    cmdSql.Parameters("@txtLastAddEditDate").Value = Now
                    cmdSql.Parameters("@Code").Value = intSqlCode
                    ' Execute Query
                    cmdSql.ExecuteNonQuery()
                    ' Close Connection 
                    If (conn.State = ConnectionState.Open) Then
                        conn.Close()
                    End If
                Case "R"
                    cls00Connection.UpdateData("DELETE FROM m21CostType WHERE TransRef='" & cls00Regional.String_Filter(GetDsValue(vDsHeader, "VOUCHERNUMBER")) & "' AND Source='" & vSource & "' AND DocType='" & vDocType & "' ")
            End Select

        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub m21CostType_UpdateReverse(ByVal pDocType As String, ByVal pTransRef As String, ByVal pSourceSqlID As Decimal, ByVal pLedgerCode As String,
                                ByVal pContactType As String, ByVal pContactCode As String, ByVal pContactName As String, ByVal pAddRef As String,
                                ByVal pTransDate As String, ByVal pCalPeriod As String, ByVal pCostType As String, ByVal pItemID As String,
                                ByVal pItemSNo As String, ByVal pCostValue As Decimal, ByVal pDescription As String, ByVal pRefComments As String,
                                ByVal pComment As String, ByVal Action As String)
        If Not (Action = "U" Or Action = "R") Then Exit Sub
        Try
            Select Case Action
                Case "U"
                    Dim intSqlCode As Integer = cls00Common.InitSqlCode("m21CostType ", "CostType", "EntryStaff", vpStaffId, vpConnStr)
                    If intSqlCode = 0 Then Exit Sub

                    Dim strSql As String = "UPDATE m21CostType set " &
                                          "TransID=@txtTransID, " &
                                          "Type=@txtType, " &
                                          "CostType=@txtCostType, " &
                                          "LedgerCode=@txtLedgerCode, " &
                                          "TransDate=@mskTransDate, " &
                                          "CalPeriod=@txtCalPeriod, " &
                                          "ContactCode=@txtContactCode, " &
                                          "CostTypeDesc=@txtDescription, " &
                                          "Comment=@txtComment, " &
                                          "CostValue=@txtCostValue, " &
                                          "ItemID=@txtItemID, " &
                                          "ItemSNo=@txtItemSNo, " &
                                          "ContactType=@txtContactType, " &
                                          "ContactName=@txtContactName, " &
                                          "Source=@txtSource, " &
                                          "DocType=@txtDocType, " &
                                          "Status=@txtStatus, " &
                                          "AddRef=@txtAddRef, " &
                                          "SourceSqlID=@txtSourceSqlID, " &
                                          "TransRef=@txtTransRef, " &
                                          "RefComments=@txtRefComments, " &
                                          "EntryStaff=@txtEntryStaff   , " &
                                          "EntryDate=@txtEntryDate   , " &
                                          "LastAddEditStaff=@txtLastAddEditStaff  , " &
                                          "LastAddEditDate=@txtLastAddEditDate  " &
                                          "WHERE Code =@Code "


                    'Establish Connection
                    Dim conn As New SqlConnection(vpConnStr)
                    conn.Open()

                    ' Create SQL Command
                    Dim cmdSql As SqlCommand = conn.CreateCommand()
                    cmdSql.CommandText = strSql

                    ' Add Command Parameters 
                    cmdSql.Parameters.Add(New SqlParameter("@txtTransID", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtType", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtCostType", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtLedgerCode", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@mskTransDate", SqlDbType.DateTime))
                    cmdSql.Parameters.Add(New SqlParameter("@txtCalPeriod", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtContactCode", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtDescription", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtComment", SqlDbType.NVarChar)).Value = pComment
                    cmdSql.Parameters.Add(New SqlParameter("@txtCostValue", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtItemID", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtItemSNo", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtContactType", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtContactName", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtSource", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtDocType", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtStatus", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtTransRef", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtAddRef", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtSourceSqlID", SqlDbType.Decimal))
                    cmdSql.Parameters.Add(New SqlParameter("@txtEntryStaff", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtEntryDate", SqlDbType.DateTime))
                    cmdSql.Parameters.Add(New SqlParameter("@txtLastAddEditStaff", SqlDbType.NVarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtLastAddEditDate", SqlDbType.DateTime))
                    cmdSql.Parameters.Add(New SqlParameter("@Code", SqlDbType.Decimal))

                    cmdSql.Parameters.Add(New SqlParameter("@txtRefComments", SqlDbType.NVarChar)).Value = pRefComments


                    ' Set Parameter Values
                    cmdSql.Parameters("@txtTransID").Value = cls00DocControl.DocControl_Add("COST", 6, pCalPeriod)
                    cmdSql.Parameters("@txtType").Value = "RENTITEM"
                    cmdSql.Parameters("@txtCostType").Value = pCostType
                    cmdSql.Parameters("@txtLedgerCode").Value = pLedgerCode
                    cmdSql.Parameters("@mskTransDate").Value = IIf(IsDate(pTransDate), pTransDate, DBNull.Value)
                    cmdSql.Parameters("@txtCalPeriod").Value = pCalPeriod
                    cmdSql.Parameters("@txtContactCode").Value = pContactCode
                    cmdSql.Parameters("@txtDescription").Value = pDescription
                    cmdSql.Parameters("@txtCostValue").Value = pCostValue
                    cmdSql.Parameters("@txtItemID").Value = pItemID
                    cmdSql.Parameters("@txtItemSNo").Value = pItemSNo
                    cmdSql.Parameters("@txtContactType").Value = pContactType
                    cmdSql.Parameters("@txtContactName").Value = pContactName
                    cmdSql.Parameters("@txtSource").Value = "ZACC"
                    cmdSql.Parameters("@txtDocType").Value = pDocType
                    cmdSql.Parameters("@txtStatus").Value = "P"
                    cmdSql.Parameters("@txtTransRef").Value = pTransRef
                    cmdSql.Parameters("@txtAddRef").Value = pAddRef
                    cmdSql.Parameters("@txtSourceSqlID").Value = pSourceSqlID
                    cmdSql.Parameters("@txtEntryStaff").Value = vpStaffId
                    cmdSql.Parameters("@txtEntryDate").Value = Now
                    cmdSql.Parameters("@txtLastAddEditStaff").Value = vpStaffId
                    cmdSql.Parameters("@txtLastAddEditDate").Value = Now
                    cmdSql.Parameters("@Code").Value = intSqlCode
                    ' Execute Query
                    cmdSql.ExecuteNonQuery()
                    ' Close Connection 
                    If (conn.State = ConnectionState.Open) Then
                        conn.Close()
                    End If
                Case "R"
                    cls00Connection.UpdateData("DELETE FROM m21CostType WHERE TransRef='" & cls00Regional.String_Filter(pTransRef) & "' AND Source='ZACC' AND DocType='" & cls00Regional.String_Filter(pDocType) & "'")
            End Select

        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub RIDP_Deposit(ByVal vDsHeader As DataSet, ByVal vDsDetail As DataSet, ByVal i As Integer)
        Dim DepositRecv As Double = 0, DepositPaid As Double = 0

        Dim Ds As New DataSet
        Ds = cls00Connection.getDataSet("select sum(isnull(B.ValueBase,0)) as ValueBaseAmt from m02recv A , m02recvdet B where  A.VoucherNumber=B.VoucherNumber AND A.PostStatus='P'  and B.SubCode ='RIDP' and B.RefType='" & GetDsValue(vDsDetail, "RefType", i) & "' and isnull(B.ValueBase,0)>0  ")
        DepositRecv = Val(GetDsValue(Ds, "ValueBaseAmt"))
        Ds = cls00Connection.getDataSet("select sum(isnull(B.ValueBase,0)) as ValueBaseAmt from m02payv A , m02payvdet B where  A.VoucherNumber=B.VoucherNumber AND A.PostStatus='P'  and B.SubCode ='RIDP' and B.RefType='" & GetDsValue(vDsDetail, "RefType", i) & "' and isnull(B.ValueBase,0)<0  ")
        DepositRecv = DepositRecv + ((-1) * Val(GetDsValue(Ds, "ValueBaseAmt")))

        Ds = cls00Connection.getDataSet("select sum(isnull(B.ValueBase,0)) as ValueBaseAmt from m02recv A , m02recvdet B where  A.VoucherNumber=B.VoucherNumber AND A.PostStatus='P'  and B.SubCode ='RIDP' and B.RefType='" & GetDsValue(vDsDetail, "RefType", i) & "' and isnull(B.ValueBase,0)<0  ")
        DepositPaid = (-1) * Val(GetDsValue(Ds, "ValueBaseAmt"))
        Ds = cls00Connection.getDataSet("select sum(isnull(B.ValueBase,0)) as ValueBaseAmt from m02payv A , m02payvdet B where  A.VoucherNumber=B.VoucherNumber AND A.PostStatus='P'  and B.SubCode ='RIDP' and B.RefType='" & GetDsValue(vDsDetail, "RefType", i) & "' and isnull(B.ValueBase,0)>0  ")
        DepositPaid = DepositPaid + Val(GetDsValue(Ds, "ValueBaseAmt"))

        cls00Connection.UpdateData("update m21Hire set DepositRecv=" & DepositRecv & " where HireAgmt='" & GetDsValue(vDsDetail, "RefType", i) & "'")
        cls00Connection.UpdateData("update m21Hire set DepositPaid=" & DepositPaid & " where HireAgmt='" & GetDsValue(vDsDetail, "RefType", i) & "'")
        Ds.Clear()
        Ds.Dispose()
    End Sub

#End Region

#Region "Rental Item Scrapped Value"

    Public Sub m21ScrappedValueRentalItem_ARIN(ByVal vDsHeader As DataSet, ByVal vDsDetail As DataSet, ByVal Action As String, ByVal i As Integer)
        If RowCount(vDsHeader) <= 0 Then Exit Sub
        If RowCount(vDsDetail) <= 0 Then Exit Sub
        If Not (Action = "U" Or Action = "R") Then Exit Sub
        Try
            Select Case Action
                Case "U"

                    Dim strSql As String = "UPDATE m21RentalItems set " &
                                    " SoldValue= isNull( SoldValue , 0) + @txtSoldValue, " &
                                    " SoldToType=@txtSoldToType , " &
                                    " SoldToCustCode=@txtSoldToCustCode , " &
                                    " SoldToCustName=@txtSoldToCustName , " &
                                    " SoldRef=@txtSoldRef , " &
                                    " SoldDate=@txtSoldDate  " &
                                    " WHERE RentItemID =@txtRentItemID "

                    ' Establish Connection 
                    Dim conn As New SqlConnection(vpConnStr)
                    conn.Open()

                    Dim dsFieldLength As New DataSet
                    dsFieldLength = pGetTableFields("m21RentalItems", vpConnStr)

                    ' Create Command  
                    Dim cmdSql As SqlCommand = conn.CreateCommand()
                    cmdSql.CommandText = strSql

                    ' Add Command Parameters 
                    cmdSql.Parameters.Add(New SqlParameter("@txtSoldValue", SqlDbType.Decimal))
                    cmdSql.Parameters.Add(New SqlParameter("@txtSoldToType", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtSoldToCustCode", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtSoldToCustName", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtSoldRef", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtSoldDate", SqlDbType.DateTime))
                    cmdSql.Parameters.Add(New SqlParameter("@txtRentItemID", SqlDbType.VarChar))

                    cmdSql.Parameters.Add(New SqlParameter("@txtFlowFrom", SqlDbType.NVarChar)).Value = "ZS"
                    cmdSql.Parameters.Add(New SqlParameter("@txtFlowTo", SqlDbType.NVarChar)).Value = "ZS"
                    cmdSql.Parameters.Add(New SqlParameter("@txtEditSource", SqlDbType.NVarChar)).Value = "ZS"
                    cmdSql.Parameters.Add(New SqlParameter("@txtLastEditDevice", SqlDbType.NVarChar)).Value = Strings.Left(SystemInformation.ComputerName, 25)

                    ' Set Parameter Values

                    cmdSql.Parameters("@txtSoldValue").Value = Val(GetDsValue(vDsDetail, "ValueBase", i))
                    cmdSql.Parameters("@txtSoldToType").Value = Strings.Left(GetDsValue(vDsHeader, "ContactType"), pGetFieldLength(dsFieldLength, "SoldToType"))
                    cmdSql.Parameters("@txtSoldToCustCode").Value = Strings.Left(GetDsValue(vDsHeader, "CustCode"), pGetFieldLength(dsFieldLength, "SoldToCustCode"))
                    cmdSql.Parameters("@txtSoldToCustName").Value = Strings.Left(GetDsValue(vDsHeader, "CustName"), pGetFieldLength(dsFieldLength, "SoldToCustName"))
                    cmdSql.Parameters("@txtSoldRef").Value = Strings.Left(GetDsValue(vDsDetail, "VoucherNumber", i), pGetFieldLength(dsFieldLength, "SoldRef"))

                    If GetDsValue(vDsHeader, "SalesDate").Trim <> "" AndAlso IsDate(GetDsValue(vDsHeader, "SalesDate")) Then
                        cmdSql.Parameters("@txtSoldDate").Value = CDate(GetDsValue(vDsHeader, "SalesDate"))
                    Else
                        cmdSql.Parameters("@txtSoldDate").Value = DBNull.Value
                    End If

                    cmdSql.Parameters("@txtRentItemID").Value = GetDsValue(vDsDetail, "RefType", i)
                    ' Execute Query
                    cmdSql.ExecuteNonQuery()

                    ' Close Connection
                    If (conn.State = ConnectionState.Open) Then
                        conn.Close()
                    End If
                Case "R"
                    Dim strSql As String = "UPDATE m21RentalItems set " &
                                           " SoldValue= isNull( SoldValue , 0)  - @txtSoldValue, " &
                                           " SoldToType=@txtSoldToType , " &
                                           " SoldToCustCode=@txtSoldToCustCode , " &
                                           " SoldToCustName=@txtSoldToCustName , " &
                                           " SoldRef=@txtSoldRef , " &
                                           " SoldDate=@txtSoldDate  " &
                                           " WHERE RentItemID =@txtRentItemID "

                    ' Establish Connection 
                    Dim conn As New SqlConnection(vpConnStr)
                    conn.Open()

                    Dim dsFieldLength As New DataSet
                    dsFieldLength = pGetTableFields("m21RentalItems", vpConnStr)

                    ' Create Command  
                    Dim cmdSql As SqlCommand = conn.CreateCommand()
                    cmdSql.CommandText = strSql

                    ' Add Command Parameters 
                    cmdSql.Parameters.Add(New SqlParameter("@txtSoldValue", SqlDbType.Decimal))
                    cmdSql.Parameters.Add(New SqlParameter("@txtSoldToType", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtSoldToCustCode", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtSoldToCustName", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtSoldRef", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtSoldDate", SqlDbType.DateTime))
                    cmdSql.Parameters.Add(New SqlParameter("@txtRentItemID", SqlDbType.VarChar))

                    cmdSql.Parameters.Add(New SqlParameter("@txtFlowFrom", SqlDbType.NVarChar)).Value = "ZS"
                    cmdSql.Parameters.Add(New SqlParameter("@txtFlowTo", SqlDbType.NVarChar)).Value = "ZS"
                    cmdSql.Parameters.Add(New SqlParameter("@txtEditSource", SqlDbType.NVarChar)).Value = "ZS"
                    cmdSql.Parameters.Add(New SqlParameter("@txtLastEditDevice", SqlDbType.NVarChar)).Value = Strings.Left(SystemInformation.ComputerName, 25)

                    ' Set Parameter Values

                    cmdSql.Parameters("@txtSoldValue").Value = Format2Value(GetDsValue(vDsDetail, "ValueBase", i))
                    cmdSql.Parameters("@txtSoldToType").Value = ""
                    cmdSql.Parameters("@txtSoldToCustCode").Value = ""
                    cmdSql.Parameters("@txtSoldToCustName").Value = ""
                    cmdSql.Parameters("@txtSoldRef").Value = ""
                    cmdSql.Parameters("@txtSoldDate").Value = DBNull.Value

                    cmdSql.Parameters("@txtRentItemID").Value = GetDsValue(vDsDetail, "RefType", i)
                    ' Execute Query
                    cmdSql.ExecuteNonQuery()

                    ' Close Connection
                    If (conn.State = ConnectionState.Open) Then
                        conn.Close()
                    End If
            End Select

        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub m21ScrappedValueAssetAccountInfo_ARIN(ByVal vDsHeader As DataSet, ByVal vDsDetail As DataSet, ByVal Action As String, ByVal i As Integer)
        If RowCount(vDsHeader) <= 0 Then Exit Sub
        If RowCount(vDsDetail) <= 0 Then Exit Sub
        If Not (Action = "U" Or Action = "R") Then Exit Sub
        Try
            Select Case Action
                Case "U"

                    Dim strSql As String = "UPDATE m09AssetAccountInfo set " &
                                    " SoldValue= isNUll( SoldValue ,0)  + @txtSoldValue, " &
                                    " SoldToType=@txtSoldToType , " &
                                    " SoldToCustCode=@txtSoldToCustCode , " &
                                    " SoldToCustName=@txtSoldToCustName , " &
                                    " SoldRef=@txtSoldRef , " &
                                    " SoldDate=@txtSoldDate  " &
                                    " WHERE RentItemID =@txtRentItemID "

                    ' Establish Connection 
                    Dim conn As New SqlConnection(vpConnStr)
                    conn.Open()

                    Dim dsFieldLength As New DataSet
                    dsFieldLength = pGetTableFields("m21RentalItems", vpConnStr)

                    ' Create Command  
                    Dim cmdSql As SqlCommand = conn.CreateCommand()
                    cmdSql.CommandText = strSql

                    ' Add Command Parameters 
                    cmdSql.Parameters.Add(New SqlParameter("@txtSoldValue", SqlDbType.Decimal))
                    cmdSql.Parameters.Add(New SqlParameter("@txtSoldToType", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtSoldToCustCode", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtSoldToCustName", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtSoldRef", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtSoldDate", SqlDbType.DateTime))
                    cmdSql.Parameters.Add(New SqlParameter("@txtRentItemID", SqlDbType.VarChar))

                    cmdSql.Parameters.Add(New SqlParameter("@txtFlowFrom", SqlDbType.NVarChar)).Value = "ZS"
                    cmdSql.Parameters.Add(New SqlParameter("@txtFlowTo", SqlDbType.NVarChar)).Value = "ZS"
                    cmdSql.Parameters.Add(New SqlParameter("@txtEditSource", SqlDbType.NVarChar)).Value = "ZS"
                    cmdSql.Parameters.Add(New SqlParameter("@txtLastEditDevice", SqlDbType.NVarChar)).Value = Strings.Left(SystemInformation.ComputerName, 25)

                    ' Set Parameter Values

                    cmdSql.Parameters("@txtSoldValue").Value = Val(GetDsValue(vDsDetail, "ValueBase", i))
                    cmdSql.Parameters("@txtSoldToType").Value = Strings.Left(GetDsValue(vDsHeader, "ContactType"), pGetFieldLength(dsFieldLength, "SoldToType"))
                    cmdSql.Parameters("@txtSoldToCustCode").Value = Strings.Left(GetDsValue(vDsHeader, "CustCode"), pGetFieldLength(dsFieldLength, "SoldToCustCode"))
                    cmdSql.Parameters("@txtSoldToCustName").Value = Strings.Left(GetDsValue(vDsHeader, "CustName"), pGetFieldLength(dsFieldLength, "SoldToCustName"))
                    cmdSql.Parameters("@txtSoldRef").Value = Strings.Left(GetDsValue(vDsDetail, "VoucherNumber", i), pGetFieldLength(dsFieldLength, "SoldRef"))

                    If GetDsValue(vDsHeader, "SalesDate").Trim <> "" AndAlso IsDate(GetDsValue(vDsHeader, "SalesDate")) Then
                        cmdSql.Parameters("@txtSoldDate").Value = CDate(GetDsValue(vDsHeader, "SalesDate"))
                    Else
                        cmdSql.Parameters("@txtSoldDate").Value = DBNull.Value
                    End If

                    cmdSql.Parameters("@txtRentItemID").Value = GetDsValue(vDsDetail, "RefType", i)
                    ' Execute Query
                    cmdSql.ExecuteNonQuery()

                    ' Close Connection
                    If (conn.State = ConnectionState.Open) Then
                        conn.Close()
                    End If
                Case "R"
                    Dim strSql As String = "UPDATE m09AssetAccountInfo set " &
                                           " SoldValue= isNUll( SoldValue ,0) - @txtSoldValue, " &
                                           " SoldToType=@txtSoldToType , " &
                                           " SoldToCustCode=@txtSoldToCustCode , " &
                                           " SoldToCustName=@txtSoldToCustName , " &
                                           " SoldRef=@txtSoldRef , " &
                                           " SoldDate=@txtSoldDate  " &
                                           " WHERE RentItemID =@txtRentItemID "

                    ' Establish Connection 
                    Dim conn As New SqlConnection(vpConnStr)
                    conn.Open()

                    Dim dsFieldLength As New DataSet
                    dsFieldLength = pGetTableFields("m21RentalItems", vpConnStr)

                    ' Create Command  
                    Dim cmdSql As SqlCommand = conn.CreateCommand()
                    cmdSql.CommandText = strSql

                    ' Add Command Parameters 
                    cmdSql.Parameters.Add(New SqlParameter("@txtSoldValue", SqlDbType.Decimal))
                    cmdSql.Parameters.Add(New SqlParameter("@txtSoldToType", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtSoldToCustCode", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtSoldToCustName", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtSoldRef", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtSoldDate", SqlDbType.DateTime))
                    cmdSql.Parameters.Add(New SqlParameter("@txtRentItemID", SqlDbType.VarChar))

                    cmdSql.Parameters.Add(New SqlParameter("@txtFlowFrom", SqlDbType.NVarChar)).Value = "ZS"
                    cmdSql.Parameters.Add(New SqlParameter("@txtFlowTo", SqlDbType.NVarChar)).Value = "ZS"
                    cmdSql.Parameters.Add(New SqlParameter("@txtEditSource", SqlDbType.NVarChar)).Value = "ZS"
                    cmdSql.Parameters.Add(New SqlParameter("@txtLastEditDevice", SqlDbType.NVarChar)).Value = Strings.Left(SystemInformation.ComputerName, 25)

                    ' Set Parameter Values

                    cmdSql.Parameters("@txtSoldValue").Value = Format2Value(GetDsValue(vDsDetail, "ValueBase", i))
                    cmdSql.Parameters("@txtSoldToType").Value = ""
                    cmdSql.Parameters("@txtSoldToCustCode").Value = ""
                    cmdSql.Parameters("@txtSoldToCustName").Value = ""
                    cmdSql.Parameters("@txtSoldRef").Value = ""
                    cmdSql.Parameters("@txtSoldDate").Value = DBNull.Value

                    cmdSql.Parameters("@txtRentItemID").Value = GetDsValue(vDsDetail, "RefType", i)
                    ' Execute Query
                    cmdSql.ExecuteNonQuery()

                    ' Close Connection
                    If (conn.State = ConnectionState.Open) Then
                        conn.Close()
                    End If
            End Select

        Catch ex As Exception
            Throw ex
        End Try
    End Sub

#End Region

#Region "Rental Item Purchase Cost"

    Public Sub m21PurchaseCostRentalItem_APIN(ByVal vDsHeader As DataSet, ByVal vDsDetail As DataSet, ByVal Action As String, ByVal i As Integer, ByVal pModule As String)
        If RowCount(vDsHeader) <= 0 Then Exit Sub
        If RowCount(vDsDetail) <= 0 Then Exit Sub
        If Not (Action = "U" Or Action = "R") Then Exit Sub
        Try
            Select Case Action
                Case "U"

                    Dim strSql As String = "UPDATE m21RentalItems set " &
                                    " PurchaseCost=@txtPurchaseCost, " &
                                    " PurchaseFromType=@txtPurchaseFromType , " &
                                    " PurchaseFromCustCode=@txtPurchaseFromCustCode , " &
                                    " PurchaseFromCustName=@txtPurchaseFromCustName , " &
                                    " PurchaseRef=@txtPurchaseRef , " &
                                    " PurchaseDate=@txtPurchaseDate  " &
                                    " WHERE RentItemID =@txtRentItemID "

                    ' Establish Connection 
                    Dim conn As New SqlConnection(vpConnStr)
                    conn.Open()

                    Dim dsFieldLength As New DataSet
                    dsFieldLength = pGetTableFields("m21RentalItems", vpConnStr)

                    ' Create Command  
                    Dim cmdSql As SqlCommand = conn.CreateCommand()
                    cmdSql.CommandText = strSql

                    ' Add Command Parameters 
                    cmdSql.Parameters.Add(New SqlParameter("@txtPurchaseCost", SqlDbType.Decimal))
                    cmdSql.Parameters.Add(New SqlParameter("@txtPurchaseFromType", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtPurchaseFromCustCode", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtPurchaseFromCustName", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtPurchaseRef", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtPurchaseDate", SqlDbType.DateTime))
                    cmdSql.Parameters.Add(New SqlParameter("@txtRentItemID", SqlDbType.VarChar))

                    cmdSql.Parameters.Add(New SqlParameter("@txtFlowFrom", SqlDbType.NVarChar)).Value = "ZS"
                    cmdSql.Parameters.Add(New SqlParameter("@txtFlowTo", SqlDbType.NVarChar)).Value = "ZS"
                    cmdSql.Parameters.Add(New SqlParameter("@txtEditSource", SqlDbType.NVarChar)).Value = "ZS"
                    cmdSql.Parameters.Add(New SqlParameter("@txtLastEditDevice", SqlDbType.NVarChar)).Value = Strings.Left(SystemInformation.ComputerName, 25)

                    ' Set Parameter Values
                    Dim dsTempRentalItem As DataSet = cls00Connection.getDataSet("SELECT PurchaseCost from m21RentalItems WHERE RentItemID='" & GetDsValue(vDsDetail, "RefType", i) & "'", vpConnStr)
                    Dim PurchaseCost As Decimal = Format2Value(GetDsValue(dsTempRentalItem, "PurchaseCost"))
                    If pModule = "APIN" Then
                        If GetDsValue(vDsDetail, "SubCode", i) = "RIPC" Then
                            Dim dsTemp As DataSet = cls00Connection.getDataSet("SELECT ValueBase from m02PayableDet WHERE RefType='" & GetDsValue(vDsDetail, "RefType", i) & "' AND SubCode ='RIPC' AND Code='" & GetDsValue(vDsDetail, "Code", i) & "'", vpConnStr)
                            PurchaseCost = PurchaseCost + Format2Value(GetDsValue(dsTemp, "ValueBase"))
                            dsTemp.Clear()
                            dsTemp.Dispose()

                            cmdSql.Parameters("@txtPurchaseRef").Value = Strings.Left(GetDsValue(vDsHeader, "ReferenceYour"), pGetFieldLength(dsFieldLength, "PurchaseRef"))
                            cmdSql.Parameters("@txtPurchaseFromType").Value = Strings.Left(GetDsValue(vDsHeader, "ContactType"), pGetFieldLength(dsFieldLength, "PurchaseFromType"))
                            cmdSql.Parameters("@txtPurchaseFromCustCode").Value = Strings.Left(GetDsValue(vDsHeader, "CustCode"), pGetFieldLength(dsFieldLength, "PurchaseFromCustCode"))
                            cmdSql.Parameters("@txtPurchaseFromCustName").Value = Strings.Left(GetDsValue(vDsHeader, "CustName"), pGetFieldLength(dsFieldLength, "PurchaseFromCustName"))
                            If GetDsValue(vDsHeader, "SalesDate").Trim <> "" AndAlso IsDate(GetDsValue(vDsHeader, "SalesDate")) Then
                                cmdSql.Parameters("@txtPurchaseDate").Value = CDate(GetDsValue(vDsHeader, "SalesDate"))
                            Else
                                cmdSql.Parameters("@txtPurchaseDate").Value = DBNull.Value
                            End If
                        End If
                    ElseIf pModule = "PAYV" Then
                        If GetDsValue(vDsDetail, "SubCode", i) = "RIPC" Then
                            PurchaseCost = PurchaseCost + Format2Value(GetDsValue(vDsDetail, "ValueBase", i))
                            cmdSql.Parameters("@txtPurchaseRef").Value = Strings.Left(GetDsValue(vDsHeader, "Comments"), pGetFieldLength(dsFieldLength, "PurchaseRef"))
                            cmdSql.Parameters("@txtPurchaseFromType").Value = Strings.Left(GetDsValue(vDsHeader, "ContactType"), pGetFieldLength(dsFieldLength, "PurchaseFromType"))
                            cmdSql.Parameters("@txtPurchaseFromCustCode").Value = Strings.Left(GetDsValue(vDsHeader, "CustomerCode"), pGetFieldLength(dsFieldLength, "PurchaseFromCustCode"))
                            cmdSql.Parameters("@txtPurchaseFromCustName").Value = Strings.Left(GetDsValue(vDsHeader, "PaymentTo"), pGetFieldLength(dsFieldLength, "PurchaseFromCustName"))
                            If GetDsValue(vDsHeader, "PaymentDate").Trim <> "" AndAlso IsDate(GetDsValue(vDsHeader, "PaymentDate")) Then
                                cmdSql.Parameters("@txtPurchaseDate").Value = CDate(GetDsValue(vDsHeader, "PaymentDate"))
                            Else
                                cmdSql.Parameters("@txtPurchaseDate").Value = DBNull.Value
                            End If
                        End If
                    ElseIf pModule = "JRNV" Then
                        If GetDsValue(vDsDetail, "Sub", i) = "RIPC" Then
                            Dim dsTemp As DataSet = cls00Connection.getDataSet("SELECT DebitBase-CreditBase AS Amount from m02JrnvDet WHERE RefType='" & GetDsValue(vDsDetail, "RefType", i) & "' AND Sub ='RIPC' AND Code='" & GetDsValue(vDsDetail, "Code", i) & "'", vpConnStr)
                            PurchaseCost = PurchaseCost + Format2Value(GetDsValue(dsTemp, "Amount"))
                            dsTemp.Clear()
                            dsTemp.Dispose()

                            cmdSql.Parameters("@txtPurchaseRef").Value = ""
                            cmdSql.Parameters("@txtPurchaseFromType").Value = Strings.Left(GetDsValue(vDsDetail, "ContactType", i), pGetFieldLength(dsFieldLength, "PurchaseFromType"))
                            cmdSql.Parameters("@txtPurchaseFromCustCode").Value = Strings.Left(GetDsValue(vDsDetail, "CustCode", i), pGetFieldLength(dsFieldLength, "PurchaseFromCustCode"))
                            cmdSql.Parameters("@txtPurchaseFromCustName").Value = Strings.Left(GetDsValue(vDsDetail, "CustName", i), pGetFieldLength(dsFieldLength, "PurchaseFromCustName"))
                            If GetDsValue(vDsHeader, "JournalDate").Trim <> "" AndAlso IsDate(GetDsValue(vDsHeader, "JournalDate")) Then
                                cmdSql.Parameters("@txtPurchaseDate").Value = CDate(GetDsValue(vDsHeader, "JournalDate"))
                            Else
                                cmdSql.Parameters("@txtPurchaseDate").Value = DBNull.Value
                            End If
                        End If

                    End If
                    cmdSql.Parameters("@txtPurchaseCost").Value = PurchaseCost
                    cmdSql.Parameters("@txtRentItemID").Value = GetDsValue(vDsDetail, "RefType", i)

                    ' Execute Query
                    cmdSql.ExecuteNonQuery()

                    ' Close Connection
                    If (conn.State = ConnectionState.Open) Then
                        conn.Close()
                    End If
                Case "R"
                    Dim strSql As String = "UPDATE m21RentalItems set " &
                                                   " PurchaseCost=@txtPurchaseCost, " &
                                                   " PurchaseFromType=@txtPurchaseFromType , " &
                                                   " PurchaseFromCustCode=@txtPurchaseFromCustCode , " &
                                                   " PurchaseFromCustName=@txtPurchaseFromCustName , " &
                                                   " PurchaseRef=@txtPurchaseRef , " &
                                               " PurchaseDate=@txtPurchaseDate  " &
                                               " WHERE RentItemID =@txtRentItemID "

                    ' Establish Connection 
                    Dim conn As New SqlConnection(vpConnStr)
                    conn.Open()

                    Dim dsFieldLength As New DataSet
                    dsFieldLength = pGetTableFields("m21RentalItems", vpConnStr)

                    ' Create Command  
                    Dim cmdSql As SqlCommand = conn.CreateCommand()
                    cmdSql.CommandText = strSql

                    ' Add Command Parameters 
                    cmdSql.Parameters.Add(New SqlParameter("@txtPurchaseCost", SqlDbType.Decimal))
                    cmdSql.Parameters.Add(New SqlParameter("@txtPurchaseFromType", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtPurchaseFromCustCode", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtPurchaseFromCustName", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtPurchaseRef", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtPurchaseDate", SqlDbType.DateTime))
                    cmdSql.Parameters.Add(New SqlParameter("@txtRentItemID", SqlDbType.VarChar))

                    cmdSql.Parameters.Add(New SqlParameter("@txtFlowFrom", SqlDbType.NVarChar)).Value = "ZS"
                    cmdSql.Parameters.Add(New SqlParameter("@txtFlowTo", SqlDbType.NVarChar)).Value = "ZS"
                    cmdSql.Parameters.Add(New SqlParameter("@txtEditSource", SqlDbType.NVarChar)).Value = "ZS"
                    cmdSql.Parameters.Add(New SqlParameter("@txtLastEditDevice", SqlDbType.NVarChar)).Value = Strings.Left(SystemInformation.ComputerName, 25)

                    ' Set Parameter Values
                    Dim dsTempRentalItem As DataSet = cls00Connection.getDataSet("SELECT PurchaseCost from m21RentalItems WHERE RentItemID='" & GetDsValue(vDsDetail, "RefType", i) & "'", vpConnStr)
                    Dim PurchaseCost As Decimal = Format2Value(GetDsValue(dsTempRentalItem, "PurchaseCost"))
                    If pModule = "APIN" Then
                        If GetDsValue(vDsDetail, "SubCode", i) = "RIPC" Then
                            Dim dsTemp As DataSet = cls00Connection.getDataSet("SELECT ValueBase from m02PayableDet WHERE RefType='" & GetDsValue(vDsDetail, "RefType", i) & "' AND SubCode ='RIPC' AND Code='" & GetDsValue(vDsDetail, "Code", i) & "'", vpConnStr)
                            PurchaseCost = PurchaseCost - Format2Value(GetDsValue(dsTemp, "ValueBase"))
                            dsTemp.Clear()
                            dsTemp.Dispose()
                        End If
                    ElseIf pModule = "PAYV" Then
                        If GetDsValue(vDsDetail, "SubCode", i) = "RIPC" Then
                            PurchaseCost = PurchaseCost - Format2Value(GetDsValue(vDsDetail, "ValueBase", i))
                        End If
                    ElseIf pModule = "JRNV" Then
                        If GetDsValue(vDsDetail, "Sub", i) = "RIPC" Then
                            Dim dsTemp As DataSet = cls00Connection.getDataSet("SELECT DebitBase-CreditBase AS Amount from m02JrnvDet WHERE RefType='" & GetDsValue(vDsDetail, "RefType", i) & "' AND Sub ='RIPC' AND Code='" & GetDsValue(vDsDetail, "Code", i) & "'", vpConnStr)
                            PurchaseCost = PurchaseCost - Format2Value(GetDsValue(dsTemp, "Amount"))
                            dsTemp.Clear()
                            dsTemp.Dispose()
                        End If

                    End If
                    dsTempRentalItem.Clear()
                    dsTempRentalItem.Dispose()

                    cmdSql.Parameters("@txtPurchaseCost").Value = PurchaseCost
                    cmdSql.Parameters("@txtPurchaseFromType").Value = ""
                    cmdSql.Parameters("@txtPurchaseFromCustCode").Value = ""
                    cmdSql.Parameters("@txtPurchaseFromCustName").Value = ""
                    cmdSql.Parameters("@txtPurchaseRef").Value = ""
                    cmdSql.Parameters("@txtPurchaseDate").Value = DBNull.Value
                    cmdSql.Parameters("@txtRentItemID").Value = GetDsValue(vDsDetail, "RefType", i)

                    ' Execute Query
                    cmdSql.ExecuteNonQuery()

                    ' Close Connection
                    If (conn.State = ConnectionState.Open) Then
                        conn.Close()
                    End If
            End Select

        Catch ex As Exception
            MsgBox("<z21Hire.m21PurchaseCostRentalItem_APIN> " & ex.Message)
        End Try
    End Sub

    Public Sub m21PurchaseCostAssetAccountInfo_APIN(ByVal vDsHeader As DataSet, ByVal vDsDetail As DataSet, ByVal Action As String, ByVal i As Integer, ByVal pModule As String)
        If RowCount(vDsHeader) <= 0 Then Exit Sub
        If RowCount(vDsDetail) <= 0 Then Exit Sub
        If Not (Action = "U" Or Action = "R") Then Exit Sub
        Try
            Select Case Action
                Case "U"

                    Dim strSql As String = "UPDATE m09AssetAccountInfo set " &
                                    " PurchaseCost=@txtPurchaseCost, " &
                                    " PurchaseFromType=@txtPurchaseFromType , " &
                                    " PurchaseFromCustCode=@txtPurchaseFromCustCode , " &
                                    " PurchaseFromCustName=@txtPurchaseFromCustName , " &
                                    " PurchaseRef=@txtPurchaseRef , " &
                                    " PurchaseDate=@txtPurchaseDate  " &
                                    " WHERE RentItemID =@txtRentItemID "

                    ' Establish Connection 
                    Dim conn As New SqlConnection(vpConnStr)
                    conn.Open()

                    Dim dsFieldLength As New DataSet
                    dsFieldLength = pGetTableFields("m21RentalItems", vpConnStr)

                    ' Create Command  
                    Dim cmdSql As SqlCommand = conn.CreateCommand()
                    cmdSql.CommandText = strSql

                    ' Add Command Parameters 
                    cmdSql.Parameters.Add(New SqlParameter("@txtPurchaseCost", SqlDbType.Decimal))
                    cmdSql.Parameters.Add(New SqlParameter("@txtPurchaseFromType", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtPurchaseFromCustCode", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtPurchaseFromCustName", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtPurchaseRef", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtPurchaseDate", SqlDbType.DateTime))
                    cmdSql.Parameters.Add(New SqlParameter("@txtRentItemID", SqlDbType.VarChar))

                    cmdSql.Parameters.Add(New SqlParameter("@txtFlowFrom", SqlDbType.NVarChar)).Value = "ZS"
                    cmdSql.Parameters.Add(New SqlParameter("@txtFlowTo", SqlDbType.NVarChar)).Value = "ZS"
                    cmdSql.Parameters.Add(New SqlParameter("@txtEditSource", SqlDbType.NVarChar)).Value = "ZS"
                    cmdSql.Parameters.Add(New SqlParameter("@txtLastEditDevice", SqlDbType.NVarChar)).Value = Strings.Left(SystemInformation.ComputerName, 25)

                    ' Set Parameter Values
                    Dim dsTempAsset As DataSet = cls00Connection.getDataSet("SELECT PurchaseCost from m09AssetAccountInfo WHERE RentItemID='" & GetDsValue(vDsDetail, "RefType", i) & "'", vpConnStr)
                    Dim PurchaseCost As Decimal = Format2Value(GetDsValue(dsTempAsset, "PurchaseCost"))

                    If pModule = "APIN" Then
                        PurchaseCost = PurchaseCost + Format2Value(GetDsValue(vDsDetail, "ValueBase", i))
                        cmdSql.Parameters("@txtPurchaseCost").Value = PurchaseCost
                        cmdSql.Parameters("@txtPurchaseFromType").Value = Strings.Left(GetDsValue(vDsHeader, "ContactType"), pGetFieldLength(dsFieldLength, "PurchaseFromType"))
                        cmdSql.Parameters("@txtPurchaseFromCustCode").Value = Strings.Left(GetDsValue(vDsHeader, "CustCode"), pGetFieldLength(dsFieldLength, "PurchaseFromCustCode"))
                        cmdSql.Parameters("@txtPurchaseFromCustName").Value = Strings.Left(GetDsValue(vDsHeader, "CustName"), pGetFieldLength(dsFieldLength, "PurchaseFromCustName"))
                        cmdSql.Parameters("@txtPurchaseRef").Value = Strings.Left(GetDsValue(vDsHeader, "ReferenceYour"), pGetFieldLength(dsFieldLength, "PurchaseRef"))
                        If GetDsValue(vDsHeader, "SalesDate").Trim <> "" AndAlso IsDate(GetDsValue(vDsHeader, "SalesDate")) Then
                            cmdSql.Parameters("@txtPurchaseDate").Value = CDate(GetDsValue(vDsHeader, "SalesDate"))
                        Else
                            cmdSql.Parameters("@txtPurchaseDate").Value = DBNull.Value
                        End If
                    ElseIf pModule = "PAYV" Then
                        If GetDsValue(vDsDetail, "SubCode", i) = "RIPC" Then
                            PurchaseCost = PurchaseCost + Format2Value(GetDsValue(vDsDetail, "ValueBase", i))
                            cmdSql.Parameters("@txtPurchaseCost").Value = PurchaseCost
                            cmdSql.Parameters("@txtPurchaseFromType").Value = Strings.Left(GetDsValue(vDsHeader, "ContactType"), pGetFieldLength(dsFieldLength, "PurchaseFromType"))
                            cmdSql.Parameters("@txtPurchaseFromCustCode").Value = Strings.Left(GetDsValue(vDsHeader, "CustomerCode"), pGetFieldLength(dsFieldLength, "PurchaseFromCustCode"))
                            cmdSql.Parameters("@txtPurchaseFromCustName").Value = Strings.Left(GetDsValue(vDsHeader, "PaymentTo"), pGetFieldLength(dsFieldLength, "PurchaseFromCustName"))
                            cmdSql.Parameters("@txtPurchaseRef").Value = Strings.Left(GetDsValue(vDsHeader, "Comments"), pGetFieldLength(dsFieldLength, "PurchaseRef"))
                            If GetDsValue(vDsHeader, "PaymentDate").Trim <> "" AndAlso IsDate(GetDsValue(vDsHeader, "paymentDate")) Then
                                cmdSql.Parameters("@txtPurchaseDate").Value = CDate(GetDsValue(vDsHeader, "paymentDate"))
                            Else
                                cmdSql.Parameters("@txtPurchaseDate").Value = DBNull.Value
                            End If
                        End If
                    ElseIf pModule = "JRNV" Then
                        PurchaseCost = PurchaseCost + Format2Value(GetDsValue(vDsDetail, "DebitBase", i)) - Format2Value(GetDsValue(vDsDetail, "CreditBase", i))
                        cmdSql.Parameters("@txtPurchaseCost").Value = PurchaseCost
                        cmdSql.Parameters("@txtPurchaseFromType").Value = Strings.Left(GetDsValue(vDsDetail, "ContactType", i), pGetFieldLength(dsFieldLength, "PurchaseFromType"))
                        cmdSql.Parameters("@txtPurchaseFromCustCode").Value = Strings.Left(GetDsValue(vDsDetail, "CustCode", i), pGetFieldLength(dsFieldLength, "PurchaseFromCustCode"))
                        cmdSql.Parameters("@txtPurchaseFromCustName").Value = Strings.Left(GetDsValue(vDsDetail, "CustName", i), pGetFieldLength(dsFieldLength, "PurchaseFromCustName"))
                        cmdSql.Parameters("@txtPurchaseRef").Value = ""
                        If GetDsValue(vDsHeader, "JournalDate").Trim <> "" AndAlso IsDate(GetDsValue(vDsHeader, "JournalDate")) Then
                            cmdSql.Parameters("@txtPurchaseDate").Value = CDate(GetDsValue(vDsHeader, "JournalDate"))
                        Else
                            cmdSql.Parameters("@txtPurchaseDate").Value = DBNull.Value
                        End If

                    End If
                    dsTempAsset.Clear()
                    dsTempAsset.Dispose()

                    cmdSql.Parameters("@txtRentItemID").Value = GetDsValue(vDsDetail, "RefType", i)

                    ' Execute Query
                    cmdSql.ExecuteNonQuery()

                    ' Close Connection
                    If (conn.State = ConnectionState.Open) Then
                        conn.Close()
                    End If

                Case "R"
                    Dim strSql As String = "UPDATE m09AssetAccountInfo set " &
                                           " PurchaseCost=@txtPurchaseCost, " &
                                           " PurchaseFromType=@txtPurchaseFromType , " &
                                           " PurchaseFromCustCode=@txtPurchaseFromCustCode , " &
                                           " PurchaseFromCustName=@txtPurchaseFromCustName , " &
                                           " PurchaseRef=@txtPurchaseRef , " &
                                           " PurchaseDate=@txtPurchaseDate  " &
                                           " WHERE RentItemID =@txtRentItemID "

                    ' Establish Connection 
                    Dim conn As New SqlConnection(vpConnStr)
                    conn.Open()

                    Dim dsFieldLength As New DataSet
                    dsFieldLength = pGetTableFields("m21RentalItems", vpConnStr)

                    ' Create Command  
                    Dim cmdSql As SqlCommand = conn.CreateCommand()
                    cmdSql.CommandText = strSql

                    ' Add Command Parameters 
                    cmdSql.Parameters.Add(New SqlParameter("@txtPurchaseCost", SqlDbType.Decimal))
                    cmdSql.Parameters.Add(New SqlParameter("@txtPurchaseFromType", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtPurchaseFromCustCode", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtPurchaseFromCustName", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtPurchaseRef", SqlDbType.VarChar))
                    cmdSql.Parameters.Add(New SqlParameter("@txtPurchaseDate", SqlDbType.DateTime))
                    cmdSql.Parameters.Add(New SqlParameter("@txtRentItemID", SqlDbType.VarChar))

                    cmdSql.Parameters.Add(New SqlParameter("@txtFlowFrom", SqlDbType.NVarChar)).Value = "ZS"
                    cmdSql.Parameters.Add(New SqlParameter("@txtFlowTo", SqlDbType.NVarChar)).Value = "ZS"
                    cmdSql.Parameters.Add(New SqlParameter("@txtEditSource", SqlDbType.NVarChar)).Value = "ZS"
                    cmdSql.Parameters.Add(New SqlParameter("@txtLastEditDevice", SqlDbType.NVarChar)).Value = Strings.Left(SystemInformation.ComputerName, 25)

                    ' Set Parameter Values
                    Dim dsTempAsset As DataSet = cls00Connection.getDataSet("SELECT PurchaseCost from m09AssetAccountInfo WHERE RentItemID='" & GetDsValue(vDsDetail, "RefType", i) & "'", vpConnStr)
                    Dim PurchaseCost As Decimal = Format2Value(GetDsValue(dsTempAsset, "PurchaseCost"))
                    If pModule = "APIN" Or pModule = "PAYV" Then
                        If GetDsValue(vDsDetail, "SubCode", i) = "RIPC" Then
                            PurchaseCost = PurchaseCost - Format2Value(GetDsValue(vDsDetail, "ValueBase", i))
                        End If
                    ElseIf pModule = "JRNV" Then
                        PurchaseCost = PurchaseCost - Format2Value(GetDsValue(vDsDetail, "DebitBase", i)) - Format2Value(GetDsValue(vDsDetail, "CreditBase", i))

                    End If
                    dsTempAsset.Clear()
                    dsTempAsset.Dispose()

                    cmdSql.Parameters("@txtPurchaseCost").Value = PurchaseCost
                    cmdSql.Parameters("@txtPurchaseFromType").Value = ""
                    cmdSql.Parameters("@txtPurchaseFromCustCode").Value = ""
                    cmdSql.Parameters("@txtPurchaseFromCustName").Value = ""
                    cmdSql.Parameters("@txtPurchaseRef").Value = ""
                    cmdSql.Parameters("@txtPurchaseDate").Value = DBNull.Value

                    cmdSql.Parameters("@txtRentItemID").Value = GetDsValue(vDsDetail, "RefType", i)

                    ' Execute Query
                    cmdSql.ExecuteNonQuery()

                    ' Close Connection
                    If (conn.State = ConnectionState.Open) Then
                        conn.Close()
                    End If
            End Select

        Catch ex As Exception
            MsgBox("<z21Hire.m21PurchaseCostAssetAccountInfo_APIN> " & ex.Message)
        End Try
    End Sub

#End Region

#Region "PRINT"
    Public Sub m21RentalContract_Print(ByVal vHireagmt As String, ByVal SystemInformationComputerName As String)
        Dim strReport As String

        strReport = "\21HIRE00.RPT"
        If cls00Common.Report_Init(vpReportDocument, strReport) = False Then Exit Sub
        'finish no use now
        'Call ProcessPrintHire()
        vpReportDocument.SetParameterValue("pHireAgmt", vHireagmt)
        'vpReportDocument.SetParameterValue("pComputer", SystemInformation.ComputerName)
        vpReportDocument.SetParameterValue("pComputer", SystemInformationComputerName)
        For i = 0 To vpReportDocument.ParameterFields.Count - 1
            Select Case vpReportDocument.ParameterFields(i).Name
                Case "pShowDamage"
                    vpReportDocument.SetParameterValue("pShowDamage", 0)
            End Select
        Next

        Dim Printing As New F00REPORT
        Printing.crvReport.ReportSource = vpReportDocument ' Set the Crystal Report -> Report Source
        Printing.ShowDialog() ' Print report in Crystal Report Viewer
        Printing.Text = Printing.Text & "RENTAL CONTRACT"
        vpReportDocument.Close()
    End Sub

    Public Sub m21RentalReplacement_Print(ByVal vNote As String)
        Dim strReport As String

        strReport = "\21ReplaceNote00.RPT"
        If cls00Common.Report_Init(vpReportDocument, strReport) = False Then Exit Sub
        'If Report_Init(vpReport, 6, "21ReplaceNote00Sub") = False Then
        '    Exit Sub
        'End If
        'on use now
        'Call ProcessPrintReplaceNote()

        vpReportDocument.SetParameterValue("pNote", vNote)
        'vpReportDocument.SetParameterValue("pComputer", SystemInformation.ComputerName)
        For i = 0 To vpReportDocument.ParameterFields.Count - 1
            Select Case vpReportDocument.ParameterFields(i).Name
                Case "pShowDamage"
                    vpReportDocument.SetParameterValue("pShowDamage", 0)
            End Select
        Next
        Dim Printing As New F00REPORT
        Printing.crvReport.ReportSource = vpReportDocument ' Set the Crystal Report -> Report Source
        Printing.ShowDialog() ' Print report in Crystal Report Viewer
        Printing.Text = Printing.Text & "REPLACEMENT NOTE"
        vpReportDocument.Close()
    End Sub

    Public Sub m21MovementNote_Print(ByVal vNote As String)
        Dim strReport As String

        strReport = "\21MovementNote00.RPT"
        If cls00Common.Report_Init(vpReportDocument, strReport) = False Then Exit Sub

        vpReportDocument.SetParameterValue("pNote", vNote)

        Dim Printing As New F00REPORT
        Printing.crvReport.ReportSource = vpReportDocument ' Set the Crystal Report -> Report Source
        Printing.ShowDialog() ' Print report in Crystal Report Viewer
        Printing.Text = Printing.Text & "MOVEMENT NOTE"
        vpReportDocument.Close()
    End Sub

    Public Sub m21RentalReturnNote_Print(ByVal vNote As String)
        Dim strReport As String
        strReport = "\21ReturnNote00.RPT"
        If cls00Common.Report_Init(vpReportDocument, strReport) = False Then Exit Sub
        vpReportDocument.SetParameterValue("pNote", vNote)
        For i = 0 To vpReportDocument.ParameterFields.Count - 1
            Select Case vpReportDocument.ParameterFields(i).Name
                Case "pShowDamage"
                    vpReportDocument.SetParameterValue("pShowDamage", 0)
            End Select
        Next

        Dim Printing As New F00REPORT
        Printing.crvReport.ReportSource = vpReportDocument ' Set the Crystal Report -> Report Source
        Printing.ShowDialog() ' Print report in Crystal Report Viewer
        Printing.Text = Printing.Text & "RETURN NOTE"
        vpReportDocument.Close()
    End Sub
#End Region
    Public Sub AddMemberTransaction(ByVal refSQLID As String, ByVal docType As String, ByVal valueBase As Decimal, ByVal memberID As String, ByVal package As String, ByVal Type As String, ByVal Cheque As String, ByVal VoucherNumber As String, Optional WeekDay As Decimal = 0, Optional WeekEnd As Decimal = 0)
        Dim ds As New DataSet
        Try
            If Type.ToUpper <> "MEMBER" Then
                ds = cls00Connection.getDataSet("select * from m21MemberPackage where MemberID='" & cls00Regional.String_Filter(memberID) & "' and Package='" & cls00Regional.String_Filter(package) & "' and Status='P'")
                If RowCount(ds) <= 0 Then
                    ds.Dispose()
                    Exit Sub
                End If
            End If

            'Dim DebitBase, CreditBase, TotalDays, WeekDay, WeekDayRate, WeekEnd, WeekEndRate As Decimal, staffID As String
            Dim DebitBase, CreditBase, TotalDays, WeekDayRate, WeekEndRate As Decimal, staffID As String
            TotalDays = 0
            WeekDayRate = 0
            WeekEndRate = 0
            'TotalDays = Val(GetDsValue(ds, "TotalDays"))
            'WeekDay = Val(GetDsValue(ds, "noweekday"))
            'WeekDayRate = Val(GetDsValue(ds, "DailyRate"))
            'WeekEnd = Val(GetDsValue(ds, "NoWeekEnd"))
            'WeekEndRate = Val(GetDsValue(ds, "DailyRate"))

            DebitBase = 0
            CreditBase = 0
            Select Case docType
                Case "PAYV"
                    If valueBase >= 0 Then
                        CreditBase = valueBase
                    Else
                        DebitBase = -valueBase
                    End If
                Case "RECV"
                    If valueBase >= 0 Then
                        DebitBase = valueBase
                    Else
                        CreditBase = -valueBase
                    End If
                Case "AR"
                    If valueBase >= 0 Then
                        DebitBase = valueBase
                    Else
                        CreditBase = -valueBase
                    End If
            End Select
            staffID = Strings.Left(cls00Regional.String_Filter(vpStaffId), 25)
            memberID = Strings.Left(cls00Regional.String_Filter(memberID), 15)
            Dim strSql As String = "insert into m21MemberTrans(RefSQLID,memberID,TransactionDate,DocType,DebitBase,CreditBase,TotalDays,WeekDay,WeekDayRate,WeekEnd,WeekEndRate ,EntryStaff,EntryDate,LastAddEditStaff,LastAddEditDate, Type, ChqNo, JournalNo, Package)"
            strSql = strSql & "values(" & refSQLID & ",'" & memberID & "',convert(datetime,'" & Now & "',103),'" & Strings.Left(cls00Regional.String_Filter(docType), 4) & "'," & DebitBase & "," & CreditBase & "," & TotalDays & "," & WeekDay & "," & WeekDayRate & "," & WeekEnd & "," & WeekEndRate & ",'" & staffID & "',convert(datetime,'" & Now & "',103),'" & staffID & "',convert(datetime,'" & Now & "',103), '" & Type & "', '" & Cheque & "', '" & VoucherNumber & "', '" & package & "')"
            cls00Connection.UpdateData(strSql)

            If Type = "USAGE" Then
                Select Case docType
                    Case "PAYV"

                    Case "AR"
                        Dim dsSalesDet As DataSet = cls00Connection.getDataSet("Select * from m02SalesDet where code = " & refSQLID)
                        Dim dsHire As DataSet = cls00Connection.getDataSet("Select CWeekDay,CWeekend,OriginDate,SchEnd from m21Hire where HireAgmt = '" & cls00Regional.String_Filter(GetDsValue(dsSalesDet, "ITEMSUBCODE")) & "'")
                        If RowCount(dsHire) > 0 Then
                            Dim SqlUpdate As String = ""

                            CreditBase = Val(GetDsValue(dsSalesDet, "ValueBase"))
                            SqlUpdate = "Update m21MemberTrans set CreditBase = " & CreditBase & ", weekday='" & Val(GetDsValue(dsHire, "CWeekDay")) * -1 & "',  weekEnd='" & Val(GetDsValue(dsHire, "CWeekend")) * -1 & "',Descrip='" & cls00Regional.String_Filter(GetDsValue(dsSalesDet, "description")) & "' " &
                            " where RefSQLID = '" & cls00Regional.String_Filter(refSQLID) & "' and DocType = '" & cls00Regional.String_Filter(docType) & "' and JournalNo = '" & cls00Regional.String_Filter(VoucherNumber) & "' and Type = 'USAGE'  "
                            cls00Connection.UpdateData(SqlUpdate)

                            If IsDate(GetDsValue(dsHire, "OriginDate")) Then
                                SqlUpdate = "Update m21MemberTrans set UDateFrom =convert(datetime,'" & GetDsValue(dsHire, "OriginDate") & "',103) " &
                            " where RefSQLID = '" & cls00Regional.String_Filter(refSQLID) & "' and DocType = '" & cls00Regional.String_Filter(docType) & "' and JournalNo = '" & cls00Regional.String_Filter(VoucherNumber) & "' and Type = 'USAGE'  "
                                cls00Connection.UpdateData(SqlUpdate)
                            End If

                            If IsDate(GetDsValue(dsHire, "SchEnd")) Then
                                SqlUpdate = "Update m21MemberTrans set UDateTo =convert(datetime,'" & GetDsValue(dsHire, "SchEnd") & "',103) " &
                            " where RefSQLID = '" & cls00Regional.String_Filter(refSQLID) & "' and DocType = '" & cls00Regional.String_Filter(docType) & "' and JournalNo = '" & cls00Regional.String_Filter(VoucherNumber) & "' and Type = 'USAGE'  "
                                cls00Connection.UpdateData(SqlUpdate)
                            End If
                        End If
                    Case "RECV"
                        Dim dsRecvDet As DataSet = cls00Connection.getDataSet("Select * from m02RecvDet where code = " & refSQLID)
                        Dim dsHire As DataSet = cls00Connection.getDataSet("Select CWeekDay,CWeekend,OriginDate,SchEnd from m21Hire where HireAgmt = '" & cls00Regional.String_Filter(GetDsValue(dsRecvDet, "ITEMSUBCODE")) & "'")
                        If RowCount(dsHire) > 0 Then
                            Dim SqlUpdate As String = ""

                            CreditBase = Val(GetDsValue(dsRecvDet, "ValueBase"))
                            SqlUpdate = "Update m21MemberTrans set CreditBase = " & CreditBase & ", weekday='" & Val(GetDsValue(dsHire, "CWeekDay")) * -1 & "',  weekEnd='" & Val(GetDsValue(dsHire, "CWeekend")) * -1 & "',Descrip='" & cls00Regional.String_Filter(GetDsValue(dsRecvDet, "description")) & "' " &
                            " where RefSQLID = '" & cls00Regional.String_Filter(refSQLID) & "' and DocType = '" & cls00Regional.String_Filter(docType) & "' and JournalNo = '" & cls00Regional.String_Filter(VoucherNumber) & "' and Type = 'USAGE'  "
                            cls00Connection.UpdateData(SqlUpdate)

                            If IsDate(GetDsValue(dsHire, "OriginDate")) Then
                                SqlUpdate = "Update m21MemberTrans set UDateFrom =convert(datetime,'" & GetDsValue(dsHire, "OriginDate") & "',103) " &
                            " where RefSQLID = '" & cls00Regional.String_Filter(refSQLID) & "' and DocType = '" & cls00Regional.String_Filter(docType) & "' and JournalNo = '" & cls00Regional.String_Filter(VoucherNumber) & "' and Type = 'USAGE'  "
                                cls00Connection.UpdateData(SqlUpdate)
                            End If

                            If IsDate(GetDsValue(dsHire, "SchEnd")) Then
                                SqlUpdate = "Update m21MemberTrans set UDateTo =convert(datetime,'" & GetDsValue(dsHire, "SchEnd") & "',103) " &
                            " where RefSQLID = '" & cls00Regional.String_Filter(refSQLID) & "' and DocType = '" & cls00Regional.String_Filter(docType) & "' and JournalNo = '" & cls00Regional.String_Filter(VoucherNumber) & "' and Type = 'USAGE'  "
                                cls00Connection.UpdateData(SqlUpdate)
                            End If
                        End If
                End Select

            End If

        Catch ex As Exception
            Throw ex
        Finally
            ds.Dispose()
        End Try
    End Sub

    Public Function pUpdateAssetsDet(pVoucherNumber As String, pBillSchedule As String, pHireAgmt As String, pRentalItemID As String) As Boolean
        pUpdateAssetsDet = False
        'original link using A.Reference=B.RentalItemID, but do the replacement then reverse update invoice got the wrong data, m21HireAsset lastbilldate cannot update  (old data SourceSql is null try to patch, but if got the replacement cannot pacth.)
        Using dsBillSchDet = cls00Connection.getDataSet("Select A.*,B.Code AssetCode From m21BillScheduleDet A Left join m21HireAssets B 
                                                            on A.HireAgmt=B.HireAgmt And A.SourceSql=B.Code where A.BillSchedule='" & pBillSchedule & "'
                                                            And A.HireAgmt='" & pHireAgmt & "' 
                                                            And A.Reference='" & pRentalItemID & "' and 
                                                            isnull(B.Code,0)<>0 Order by A.HireAgmt,A.Code Desc")
            If RowCount(dsBillSchDet) > 0 Then
                For i = 0 To RowCount(dsBillSchDet) - 1
                    Using dsBillEnd = cls00Connection.getDataSet("Select top " & Val(GetDsValue(dsBillSchDet, "Qty", i)) & " Code 
                                                                  from m21HireAssetsDet where HireAgmt='" & GetDsValue(dsBillSchDet, "HireAgmt", i) &
                                                                 "' and RefSqlCode='" & GetDsValue(dsBillSchDet, "AssetCode", i) & "' and 
                                                                    BillEndDate is not null and  Convert (DateTime , BillEndDate , 103 ) = " &
                                                                   " Convert (DateTime , '" & GetDsValue(dsBillSchDet, "Rentto", i) & "' , 103 ) 
                                                                   and  Convert (DateTime , LastBillDate , 103 ) = " &
                                                                   "DateAdd (day , -1 ,  Convert (DateTime , '" & GetDsValue(dsBillSchDet, "RentFrom", i) & "' , 103 ) ) 
                                                                   ")
                        If RowCount(dsBillEnd) > 0 Then
                            Dim lsCodes As New List(Of Integer)
                            Dim strSql = ""
                            For Each row In dsBillEnd.Tables(0).Rows
                                lsCodes.Add(row!Code)
                                If pCheckIsLastBill(GetDsValue(dsBillSchDet, "RentTo", i), DBNull2Str(row!Code)) Then
                                    strSql = strSql & "Update m21HireAssetsDet set LastBillDate=convert(date,'" & GetDsValue(dsBillSchDet, "RentTo", i) & "',103) where RefSqlCode='" & GetDsValue(dsBillSchDet, "AssetCode", i) & "' and Code =" & DBNull2Str(row!Code) & vbCrLf
                                End If
                            Next
                            If strSql <> "" Then cls00Connection.UpdateData(strSql)
                            Call pInsertAssetsDetTrans(pVoucherNumber, GetDsValue(dsBillSchDet, "HireAgmt", i), GetDsValue(dsBillSchDet, "Code", i), lsCodes)

                        Else
                            Dim dsHADetCode = cls00Connection.getDataSet("Select top " & Val(GetDsValue(dsBillSchDet, "Qty", i)) & " Code 
                                                                    from m21HireAssetsDet where HireAgmt='" & GetDsValue(dsBillSchDet, "HireAgmt", i) & "'
                                                                    and RefSqlCode='" & GetDsValue(dsBillSchDet, "AssetCode", i) & "' and (ISNULL(BillEndDate, '') > ISNULL(LastBillDate, '') OR 
                                                                    BillEndDate is null) Order by Code")
                            If RowCount(dsHADetCode) > 0 Then
                                Dim lsCodes As New List(Of Integer)
                                Dim strSql = ""
                                For Each row In dsHADetCode.Tables(0).Rows
                                    lsCodes.Add(row!Code)
                                    If pCheckIsLastBill(GetDsValue(dsBillSchDet, "RentTo", i), DBNull2Str(row!Code)) Then
                                        strSql = strSql & "Update m21HireAssetsDet set LastBillDate=convert(date,'" & GetDsValue(dsBillSchDet, "RentTo", i) & "',103) where RefSqlCode='" & GetDsValue(dsBillSchDet, "AssetCode", i) & "' and Code =" & DBNull2Str(row!Code) & vbCrLf
                                    End If
                                Next
                                If strSql <> "" Then cls00Connection.UpdateData(strSql)
                                Call pInsertAssetsDetTrans(pVoucherNumber, GetDsValue(dsBillSchDet, "HireAgmt", i), GetDsValue(dsBillSchDet, "Code", i), lsCodes)
                            End If
                            dsHADetCode.Dispose()
                        End If
                    End Using
                Next
                cls00Common.pProcessNullFields("m21HireAssetsDet", vpConnStr, "HireAgmt='" & GetDsValue(dsBillSchDet, "HireAgmt") & "'")
            End If
        End Using
        pUpdateAssetsDet = True
    End Function

    Private Function pCheckIsLastBill(pRentTo As String, pHADetCode As String) As Boolean
        pCheckIsLastBill = True
        If Not IsDate(pRentTo) Then Exit Function
        Dim strSql = "Select max(isnull(B.RentTo,'')) LastRentTo from m21HireAssetsDetTrans A Left Join m21BillScheDuleDet B on A.BillSchDetCode=B.Code 
                        where AssetsDetCode=" & pHADetCode
        Using ds = cls00Connection.getDataSet(strSql)
            If RowCount(ds) > 0 Then
                If Not IsDate(GetDsValue(ds, "LastRentTo")) Then Exit Function
                If CDate(GetDsValue(ds, "LastRentTo")).Date > CDate(pRentTo).Date Then
                    pCheckIsLastBill = False
                End If
            End If
        End Using
    End Function

    Public Function pInsertAssetsDetTrans(pInvNo As String, pHireAgmt As String, pBillSchDetCode As Integer, pUpdateCodes As List(Of Integer)) As Boolean
        pInsertAssetsDetTrans = False
        Dim strSql = ""
        For Each code In pUpdateCodes
            strSql = "Insert Into m21HireAssetsDetTrans(InvoiceNo,HireAgmt,AssetsDetCode,BillSchDetCode,EntryDate,EntryStaff)
                    values('" & pInvNo & "','" & pHireAgmt & "'," & code & "," & pBillSchDetCode & ",GETDATE(),'" & vpStaffId & "')"
            cls00Connection.UpdateData(strSql)
        Next
        pInsertAssetsDetTrans = True
    End Function

    Public Function pCheckReverseAssetsDetTrans(pInvNo As String) As Boolean
        pCheckReverseAssetsDetTrans = False
        Using dsTrans = cls00Connection.getDataSet("select * from (
                                                    SELECT B.RentTo, A.AssetsDetCode, B.SalesNo,
                                                      ROW_NUMBER() OVER (PARTITION BY assetsdetcode ORDER BY rentto DESC) AS rn
                                                    FROM m21HireAssetsDetTrans A INNER JOIN m21BillScheduleDet B
                                                      ON A.InvoiceNo = B.SalesNo AND A.BillSchDetCode = B.Code
                                                    WHERE A.AssetsDetCode IN (SELECT A.code FROM m21HireAssetsDet A
                                                    INNER JOIN m21HireAssetsDetTrans B ON A.code = B.AssetsDetCode
                                                    WHERE B.InvoiceNo = '" & pInvNo & "')
                                                ) A where rn=1 ORDER BY A.AssetsDetCode, A.RentTo DESC")
            If dsTrans.Tables(0).Select("SalesNo<>'" & pInvNo & "'").Count > 0 Then
                Exit Function
            End If
        End Using
        pCheckReverseAssetsDetTrans = True
    End Function

    Public Function pReverseAssetsDet(pInvNo As String) As Boolean
        pReverseAssetsDet = False
        'If pCheckReverseAssetsDetTrans(pInvNo) = False Then Exit Function
        Dim dsTransLatestBill = cls00Connection.getDataSet("Select * From m21HireAssetsDetTrans where InvoiceNo='" & pInvNo & "' Order By AssetsDetCode")
        If RowCount(dsTransLatestBill) > 0 Then
            For i = 0 To RowCount(dsTransLatestBill) - 1
                Dim AssetDetCode = GetDsValue(dsTransLatestBill, "AssetsDetCode", i)
                Using dsTrans = cls00Connection.getDataSet("select * from (
                                                    SELECT B.RentTo, A.AssetsDetCode, B.SalesNo,
                                                      ROW_NUMBER() OVER (PARTITION BY assetsdetcode ORDER BY rentto DESC) AS rn
                                                    FROM m21HireAssetsDetTrans A INNER JOIN m21BillScheduleDet B
                                                      ON A.InvoiceNo = B.SalesNo AND A.BillSchDetCode = B.Code
                                                    WHERE A.AssetsDetCode IN (SELECT AssetsDetCode From m21HireAssetsDetTrans 
                                                    WHERE InvoiceNo = '" & pInvNo & "')
                                                ) A where rn=2 AND AssetsDetCode = '" & AssetDetCode & "' ORDER BY A.AssetsDetCode, A.RentTo DESC")
                    Dim strSql = ""
                    strSql = "Delete From m21HireAssetsDetTrans Where InvoiceNo='" & pInvNo & "' And AssetsDetCode='" & AssetDetCode & "'"
                    cls00Connection.UpdateData(strSql)

                    If RowCount(dsTrans) > 0 Then
                        If pCheckIsLastBill(GetDsValue(dsTrans, "RentTo"), AssetDetCode) Then
                            strSql = "Update m21HireAssetsDet set LastBillDate=convert(date,'" & GetDsValue(dsTrans, "RentTo") & "',103) Where Code=" & AssetDetCode & vbCrLf & vbCrLf
                        End If
                    Else
                        strSql = "Update m21HireAssetsDet set LastBillDate=NULL Where Code=" & AssetDetCode
                    End If
                    cls00Connection.UpdateData(strSql)
                End Using
            Next
        End If
        dsTransLatestBill.Dispose()
        pReverseAssetsDet = True
    End Function

    Public Function isConsolidateInvoiceInvoiceBy()
        isConsolidateInvoiceInvoiceBy = False

        If vppConsolidateInvoiceByCustomer.ToUpper = "CUSTOMER" Or vppConsolidateInvoiceByCustomer.ToUpper = "CUSTOMERBRANCH" Or vppConsolidateInvoiceByCustomer.ToUpper = "CUSTOMERBRANCHPO" Then
            isConsolidateInvoiceInvoiceBy = True
        End If
    End Function
End Class
