Imports ZLibrary
Imports System.Data.SqlClient
Imports System.IO
Imports ZSelection

Public Class z21Depreciation
    Public Function m21DepreciationTransaction_Insert(ByVal pAction As String, ByVal pRentalItemID As String, ByVal pSubCode As String, ByVal pDocType As String, ByVal pDocRef As String, ByVal pDocDate As String, ByVal pDepreciationAmt As Decimal, ByVal pDepreciationYear As Integer, ByVal pDescription As String) As Boolean
        m21DepreciationTransaction_Insert = False
        Dim conn As New SqlConnection(vpConnStr)
        Try
            Select Case pAction.ToUpper
                Case "U"

                    Dim intSqlCode As Integer = cls02Jrnv.InitSqlCode("m21RentalItemDepreciationTransaction", "RentalItemID", "EntryStaff", vpStaffId, vpConnStr)
                    If intSqlCode = 0 Then Exit Function

                    Dim AssetID As String = ""
                    Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT ItemSourceID FROM m21RentalItems WHERE RentItemID=N'" & cls00Regional.String_Filter(pRentalItemID) & "' AND ItemSource='ASST' ")
                    If RowCount(dsTmp) <> 0 Then
                        AssetID = GetDsValue(dsTmp, "ItemSourceID")
                    End If
                    dsTmp.Clear()
                    dsTmp.Dispose()

                    Dim sqlStr As String = "update m21RentalItemDepreciationTransaction set " &
                                           "RentalItemID=@txtRentalItemID," &
                                           "SubCode=@txtSubCode," &
                                           "DocType=@txtDocType," &
                                           "DocRef=@txtDocRef," &
                                           "AssetID=@txtAssetID," &
                                           "DocDate=@mskDocDate," &
                                           "DepreciationAmt=@txtDepreciationAmt," &
                                           "DepreciationYear=@txtDepreciationYear," &
                                           "Description=@txtDescription," &
                                           "EntryStaff=@txtEntryStaff," &
                                           "EntryDate=@mskEntryDate," &
                                           "LastAddEditStaff=@txtLastAddEditStaff," &
                                           "LastAddEditDate=@mskLastAddEditDate " &
                                           " where code = " & intSqlCode

                    conn.Open()

                    ' Create SQL Command
                    Dim MyCommand As SqlCommand = conn.CreateCommand()
                    MyCommand.CommandText = sqlStr

                    Dim dsLength As New DataSet
                    dsLength = pGetTableFields("m21RentalItemDepreciationTransaction", vpConnStr)
                    ' Add Parameter
                    MyCommand.Parameters.Add(New SqlParameter("@txtRentalItemID", SqlDbType.NVarChar)).Value = Strings.Left(pRentalItemID, pGetFieldLength(dsLength, "RentalItemID"))
                    MyCommand.Parameters.Add(New SqlParameter("@txtSubCode", SqlDbType.NVarChar)).Value = Strings.Left(pSubCode, pGetFieldLength(dsLength, "SubCode"))
                    MyCommand.Parameters.Add(New SqlParameter("@txtDocType", SqlDbType.NVarChar)).Value = Strings.Left(pDocType, pGetFieldLength(dsLength, "DocType"))
                    MyCommand.Parameters.Add(New SqlParameter("@txtDocRef", SqlDbType.NVarChar)).Value = Strings.Left(pDocRef, pGetFieldLength(dsLength, "DocRef"))
                    MyCommand.Parameters.Add(New SqlParameter("@txtAssetID", SqlDbType.NVarChar)).Value = Strings.Left(AssetID, pGetFieldLength(dsLength, "AssetID"))
                    MyCommand.Parameters.Add(New SqlParameter("@mskDocDate", SqlDbType.DateTime)).Value = IIf(IsDate(pDocDate), pDocDate, DBNull.Value)
                    MyCommand.Parameters.Add(New SqlParameter("@txtDepreciationAmt", SqlDbType.Decimal)).Value = pDepreciationAmt
                    MyCommand.Parameters.Add(New SqlParameter("@txtDepreciationYear", SqlDbType.Int)).Value = pDepreciationYear
                    MyCommand.Parameters.Add(New SqlParameter("@txtDescription", SqlDbType.NVarChar)).Value = Strings.Left(pDescription, pGetFieldLength(dsLength, "Description"))
                    MyCommand.Parameters.Add(New SqlParameter("@txtEntryStaff", SqlDbType.NVarChar)).Value = Strings.Left(vpStaffId, pGetFieldLength(dsLength, "EntryStaff"))
                    MyCommand.Parameters.Add(New SqlParameter("@mskEntryDate", SqlDbType.DateTime)).Value = Now
                    MyCommand.Parameters.Add(New SqlParameter("@txtLastAddEditStaff", SqlDbType.NVarChar)).Value = Strings.Left(vpStaffId, pGetFieldLength(dsLength, "LastAddEditStaff"))
                    MyCommand.Parameters.Add(New SqlParameter("@mskLastAddEditDate", SqlDbType.DateTime)).Value = Now


                    ' Execute SQL Query
                    MyCommand.ExecuteNonQuery()
                    m21DepreciationTransaction_Insert = True
                Case "R"
                    cls00Connection.UpdateData("delete from m21RentalItemDepreciationTransaction where RentalItemID=N'" & cls00Regional.String_Filter(pRentalItemID) & "' and DocType=N'" & pDocType & "' and DocRef=N'" & cls00Regional.String_Filter(pDocRef) & "' and SubCode=N'" & cls00Regional.String_Filter(pSubCode) & "' ")
                    m21DepreciationTransaction_Insert = True
            End Select

            Call pReCalculateAccumulatedDepreciationAmt(pRentalItemID, pDocType, pDepreciationYear)
            Call pUpdateRentalItemDepreciationCost(pRentalItemID)

        Catch ex As Exception
            Throw ex
        Finally
            ' Close Connection
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        End Try
    End Function

    Public Function m21DepreciationTransaction_Insert_ForAsset(ByVal pAction As String, ByVal pAssetID As String, ByVal pSubCode As String, ByVal pDocType As String, ByVal pDocRef As String, ByVal pDocDate As String, ByVal pDepreciationAmt As Decimal, ByVal pDepreciationYear As Integer, ByVal pDescription As String) As Boolean
        m21DepreciationTransaction_Insert_ForAsset = False
        Dim conn As New SqlConnection(vpConnStr)
        Try
            Select Case pAction.ToUpper
                Case "U"

                    Dim intSqlCode As Integer = cls02Jrnv.InitSqlCode("m21RentalItemDepreciationTransaction", "RentalItemID", "EntryStaff", vpStaffId, vpConnStr)
                    If intSqlCode = 0 Then Exit Function

                    Dim RentItemID As String = ""
                    Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT RentItemID FROM m21RentalItems WHERE ItemSourceID=N'" & cls00Regional.String_Filter(pAssetID) & "' AND ItemSource='ASST' ")
                    If RowCount(dsTmp) <> 0 Then
                        RentItemID = GetDsValue(dsTmp, "RentItemID")
                    End If
                    dsTmp.Clear()
                    dsTmp.Dispose()

                    Dim sqlStr As String = "update m21RentalItemDepreciationTransaction set " &
                                           "RentalItemID=@txtRentalItemID," &
                                           "SubCode=@txtSubCode," &
                                           "DocType=@txtDocType," &
                                           "DocRef=@txtDocRef," &
                                           "AssetID=@txtAssetID," &
                                           "DocDate=@mskDocDate," &
                                           "DepreciationAmt=@txtDepreciationAmt," &
                                           "DepreciationYear=@txtDepreciationYear," &
                                           "Description=@txtDescription," &
                                           "EntryStaff=@txtEntryStaff," &
                                           "EntryDate=@mskEntryDate," &
                                           "LastAddEditStaff=@txtLastAddEditStaff," &
                                           "LastAddEditDate=@mskLastAddEditDate " &
                                           " where code = " & intSqlCode

                    conn.Open()

                    ' Create SQL Command
                    Dim MyCommand As SqlCommand = conn.CreateCommand()
                    MyCommand.CommandText = sqlStr

                    Dim dsLength As New DataSet
                    dsLength = pGetTableFields("m21RentalItemDepreciationTransaction", vpConnStr)
                    ' Add Parameter
                    MyCommand.Parameters.Add(New SqlParameter("@txtRentalItemID", SqlDbType.NVarChar)).Value = Strings.Left(RentItemID, pGetFieldLength(dsLength, "RentalItemID"))
                    MyCommand.Parameters.Add(New SqlParameter("@txtSubCode", SqlDbType.NVarChar)).Value = Strings.Left(pSubCode, pGetFieldLength(dsLength, "SubCode"))
                    MyCommand.Parameters.Add(New SqlParameter("@txtDocType", SqlDbType.NVarChar)).Value = Strings.Left(pDocType, pGetFieldLength(dsLength, "DocType"))
                    MyCommand.Parameters.Add(New SqlParameter("@txtDocRef", SqlDbType.NVarChar)).Value = Strings.Left(pDocRef, pGetFieldLength(dsLength, "DocRef"))
                    MyCommand.Parameters.Add(New SqlParameter("@txtAssetID", SqlDbType.NVarChar)).Value = Strings.Left(pAssetID, pGetFieldLength(dsLength, "AssetID"))
                    MyCommand.Parameters.Add(New SqlParameter("@mskDocDate", SqlDbType.DateTime)).Value = IIf(IsDate(pDocDate), pDocDate, DBNull.Value)
                    MyCommand.Parameters.Add(New SqlParameter("@txtDepreciationAmt", SqlDbType.Decimal)).Value = pDepreciationAmt
                    MyCommand.Parameters.Add(New SqlParameter("@txtDepreciationYear", SqlDbType.Int)).Value = pDepreciationYear
                    MyCommand.Parameters.Add(New SqlParameter("@txtDescription", SqlDbType.NVarChar)).Value = Strings.Left(pDescription, pGetFieldLength(dsLength, "Description"))
                    MyCommand.Parameters.Add(New SqlParameter("@txtEntryStaff", SqlDbType.NVarChar)).Value = Strings.Left(vpStaffId, pGetFieldLength(dsLength, "EntryStaff"))
                    MyCommand.Parameters.Add(New SqlParameter("@mskEntryDate", SqlDbType.DateTime)).Value = Now
                    MyCommand.Parameters.Add(New SqlParameter("@txtLastAddEditStaff", SqlDbType.NVarChar)).Value = Strings.Left(vpStaffId, pGetFieldLength(dsLength, "LastAddEditStaff"))
                    MyCommand.Parameters.Add(New SqlParameter("@mskLastAddEditDate", SqlDbType.DateTime)).Value = Now


                    ' Execute SQL Query
                    MyCommand.ExecuteNonQuery()
                    m21DepreciationTransaction_Insert_ForAsset = True
                Case "R"
                    cls00Connection.UpdateData("delete from m21RentalItemDepreciationTransaction where AssetID=N'" & cls00Regional.String_Filter(pAssetID) & "' and DocType=N'" & pDocType & "' and DocRef=N'" & cls00Regional.String_Filter(pDocRef) & "' and SubCode=N'" & cls00Regional.String_Filter(pSubCode) & "' ")
                    m21DepreciationTransaction_Insert_ForAsset = True
            End Select

            Call pReCalculateAccumulatedDepreciationAmt_ForAsset(pAssetID, pDocType, pDepreciationYear)
            Call pUpdateRentalItemDepreciationCost_ForAsset(pAssetID)

        Catch ex As Exception
            Throw ex
        Finally
            ' Close Connection
            If (conn.State = ConnectionState.Open) Then
                conn.Close()
            End If
        End Try
    End Function

    Public Function pUpdateRentalItemDepreciationCost_ForAsset(ByVal pAssetID As String) As Boolean
        pUpdateRentalItemDepreciationCost_ForAsset = False
        Dim DepreciationCost As Decimal = 0
        Dim dsTemp As New DataSet
        Try
            dsTemp = cls00Connection.getDataSet("select isnull(AccumDepreAmt5th,0) +isnull(AccumDepreAmt6th,0)+isnull(AccumDepreAmt7th,0)+isnull(AccumDepreAmt8th,0)+isnull(AccumDepreAmt9th,0)+isnull(AccumDepreAmt10th,0) as DepreciationCost from m21RentalItemDepreciation where AssetID=N'" & cls00Regional.String_Filter(pAssetID) & "'")
            If RowCount(dsTemp) > 0 Then DepreciationCost = Val(GetDsValue(dsTemp, "DepreciationCost"))

            cls00Connection.UpdateData("Update m09AssetAccountInfo set DepreciationCost = " & DepreciationCost & " where AssetID=N'" & cls00Regional.String_Filter(pAssetID) & "'")
            dsTemp.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function pUpdateRentalItemDepreciationCost(ByVal pRentalItemID As String) As Boolean
        pUpdateRentalItemDepreciationCost = False
        Dim DepreciationCost As Decimal = 0
        Dim dsTemp As New DataSet
        Try
            dsTemp = cls00Connection.getDataSet("select isnull(AccumDepreAmt5th,0) +isnull(AccumDepreAmt6th,0)+isnull(AccumDepreAmt7th,0)+isnull(AccumDepreAmt8th,0)+isnull(AccumDepreAmt9th,0)+isnull(AccumDepreAmt10th,0) as DepreciationCost from m21RentalItemDepreciation where RentalItemID=N'" & cls00Regional.String_Filter(pRentalItemID) & "'")
            If RowCount(dsTemp) > 0 Then DepreciationCost = Val(GetDsValue(dsTemp, "DepreciationCost"))

            cls00Connection.UpdateData("Update m21RentalItems set DepreciationCost = " & DepreciationCost & " where RentItemID=N'" & cls00Regional.String_Filter(pRentalItemID) & "'")
            dsTemp.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function pReCalculateAccumulatedDepreciationAmt(ByVal pRentalItemID As String, ByVal pDocType As String, ByVal pYear As Integer) As Boolean
        pReCalculateAccumulatedDepreciationAmt = False
        Try
            If pYear <= 0 Then Exit Function
            Dim accumDepreAmt As Decimal = 0, LastDocDate = "null"
            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("select top 1  DocDate  from m21RentalItemDepreciationTransaction where RentalItemID=N'" & cls00Regional.String_Filter(pRentalItemID) & "' and DocType=N'" & pDocType & "' order by DocDate desc")
            If RowCount(dsTemp) > 0 Then
                If IsDate(GetDsValue(dsTemp, "DocDate")) Then
                    LastDocDate = "convert(datetime,'" & CDate(GetDsValue(dsTemp, "DocDate")).ToString("dd/MM/yyyy HH:mm") & "',103)"
                End If
            End If
            If pYear >= 1 And pYear <= 5 Then
                dsTemp = cls00Connection.getDataSet("select sum(isnull(DepreciationAmt,0)) as accumDepreAmt from m21RentalItemDepreciationTransaction where RentalItemID=N'" & cls00Regional.String_Filter(pRentalItemID) & "' and DocType=N'" & pDocType & "' and DepreciationYear>=0 and DepreciationYear<=5")
                If RowCount(dsTemp) > 0 Then
                    accumDepreAmt = Val(GetDsValue(dsTemp, "accumDepreAmt"))
                End If

                cls00Connection.UpdateData("update m21RentalItemDepreciation set AccumDepreAmt5th =" & accumDepreAmt & ",LastDocDate=" & LastDocDate & " where RentalItemID=N'" & cls00Regional.String_Filter(pRentalItemID) & "'")
            ElseIf pYear = 6 Then
                dsTemp = cls00Connection.getDataSet("select sum(isnull(DepreciationAmt,0)) as accumDepreAmt from m21RentalItemDepreciationTransaction where RentalItemID=N'" & cls00Regional.String_Filter(pRentalItemID) & "' and DocType=N'" & pDocType & "' and DepreciationYear=6 ")
                If RowCount(dsTemp) > 0 Then
                    accumDepreAmt = Val(GetDsValue(dsTemp, "accumDepreAmt"))
                End If
                cls00Connection.UpdateData("update m21RentalItemDepreciation set AccumDepreAmt6th =" & accumDepreAmt & ",LastDocDate=" & LastDocDate & " where RentalItemID=N'" & cls00Regional.String_Filter(pRentalItemID) & "'")
            ElseIf pYear = 7 Then
                dsTemp = cls00Connection.getDataSet("select sum(isnull(DepreciationAmt,0)) as accumDepreAmt from m21RentalItemDepreciationTransaction where RentalItemID=N'" & cls00Regional.String_Filter(pRentalItemID) & "' and DocType=N'" & pDocType & "' and DepreciationYear=7 ")
                If RowCount(dsTemp) > 0 Then
                    accumDepreAmt = Val(GetDsValue(dsTemp, "accumDepreAmt"))
                End If
                cls00Connection.UpdateData("update m21RentalItemDepreciation set AccumDepreAmt7th =" & accumDepreAmt & ",LastDocDate=" & LastDocDate & " where RentalItemID=N'" & cls00Regional.String_Filter(pRentalItemID) & "'")
            ElseIf pYear = 8 Then
                dsTemp = cls00Connection.getDataSet("select sum(isnull(DepreciationAmt,0)) as accumDepreAmt from m21RentalItemDepreciationTransaction where RentalItemID=N'" & cls00Regional.String_Filter(pRentalItemID) & "' and DocType=N'" & pDocType & "' and DepreciationYear=8 ")
                If RowCount(dsTemp) > 0 Then
                    accumDepreAmt = Val(GetDsValue(dsTemp, "accumDepreAmt"))

                End If
                cls00Connection.UpdateData("update m21RentalItemDepreciation set AccumDepreAmt8th =" & accumDepreAmt & ",LastDocDate=" & LastDocDate & " where RentalItemID=N'" & cls00Regional.String_Filter(pRentalItemID) & "'")
            ElseIf pYear = 9 Then
                dsTemp = cls00Connection.getDataSet("select sum(isnull(DepreciationAmt,0)) as accumDepreAmt from m21RentalItemDepreciationTransaction where RentalItemID=N'" & cls00Regional.String_Filter(pRentalItemID) & "' and DocType=N'" & pDocType & "' and DepreciationYear=9 ")
                If RowCount(dsTemp) > 0 Then
                    accumDepreAmt = Val(GetDsValue(dsTemp, "accumDepreAmt"))
                End If
                cls00Connection.UpdateData("update m21RentalItemDepreciation set AccumDepreAmt9th =" & accumDepreAmt & ",LastDocDate=" & LastDocDate & " where RentalItemID=N'" & cls00Regional.String_Filter(pRentalItemID) & "'")
            ElseIf pYear = 10 Then
                dsTemp = cls00Connection.getDataSet("select sum(isnull(DepreciationAmt,0)) as accumDepreAmt from m21RentalItemDepreciationTransaction where RentalItemID=N'" & cls00Regional.String_Filter(pRentalItemID) & "' and DocType=N'" & pDocType & "' and DepreciationYear=10 ")
                If RowCount(dsTemp) > 0 Then
                    accumDepreAmt = Val(GetDsValue(dsTemp, "accumDepreAmt"))
                End If
                cls00Connection.UpdateData("update m21RentalItemDepreciation set AccumDepreAmt10th =" & accumDepreAmt & ",LastDocDate=" & LastDocDate & " where RentalItemID=N'" & cls00Regional.String_Filter(pRentalItemID) & "'")
            End If

            pReCalculateAccumulatedDepreciationAmt = True
            dsTemp.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function

    Public Function pReCalculateAccumulatedDepreciationAmt_ForAsset(ByVal pAssetID As String, ByVal pDocType As String, ByVal pYear As Integer) As Boolean
        pReCalculateAccumulatedDepreciationAmt_ForAsset = False
        Try
            If pYear <= 0 Then Exit Function
            Dim accumDepreAmt As Decimal = 0, LastDocDate = "null"
            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSet("select top 1  DocDate  from m21RentalItemDepreciationTransaction where AssetID=N'" & cls00Regional.String_Filter(pAssetID) & "' and DocType=N'" & pDocType & "' order by DocDate desc")
            If RowCount(dsTemp) > 0 Then
                If IsDate(GetDsValue(dsTemp, "DocDate")) Then
                    LastDocDate = "convert(datetime,'" & CDate(GetDsValue(dsTemp, "DocDate")).ToString("dd/MM/yyyy HH:mm") & "',103)"
                End If
            End If
            If pYear >= 1 And pYear <= 5 Then
                dsTemp = cls00Connection.getDataSet("select sum(isnull(DepreciationAmt,0)) as accumDepreAmt from m21RentalItemDepreciationTransaction where AssetID=N'" & cls00Regional.String_Filter(pAssetID) & "' and DocType=N'" & pDocType & "' and DepreciationYear>=0 and DepreciationYear<=5")
                If RowCount(dsTemp) > 0 Then
                    accumDepreAmt = Val(GetDsValue(dsTemp, "accumDepreAmt"))
                End If

                cls00Connection.UpdateData("update m21RentalItemDepreciation set AccumDepreAmt5th =" & accumDepreAmt & ",LastDocDate=" & LastDocDate & " where AssetID=N'" & cls00Regional.String_Filter(pAssetID) & "'")
            ElseIf pYear = 6 Then
                dsTemp = cls00Connection.getDataSet("select sum(isnull(DepreciationAmt,0)) as accumDepreAmt from m21RentalItemDepreciationTransaction where AssetID=N'" & cls00Regional.String_Filter(pAssetID) & "' and DocType=N'" & pDocType & "' and DepreciationYear=6 ")
                If RowCount(dsTemp) > 0 Then
                    accumDepreAmt = Val(GetDsValue(dsTemp, "accumDepreAmt"))
                End If
                cls00Connection.UpdateData("update m21RentalItemDepreciation set AccumDepreAmt6th =" & accumDepreAmt & ",LastDocDate=" & LastDocDate & " where AssetID=N'" & cls00Regional.String_Filter(pAssetID) & "'")
            ElseIf pYear = 7 Then
                dsTemp = cls00Connection.getDataSet("select sum(isnull(DepreciationAmt,0)) as accumDepreAmt from m21RentalItemDepreciationTransaction where AssetID=N'" & cls00Regional.String_Filter(pAssetID) & "' and DocType=N'" & pDocType & "' and DepreciationYear=7 ")
                If RowCount(dsTemp) > 0 Then
                    accumDepreAmt = Val(GetDsValue(dsTemp, "accumDepreAmt"))
                End If
                cls00Connection.UpdateData("update m21RentalItemDepreciation set AccumDepreAmt7th =" & accumDepreAmt & ",LastDocDate=" & LastDocDate & " where AssetID=N'" & cls00Regional.String_Filter(pAssetID) & "'")
            ElseIf pYear = 8 Then
                dsTemp = cls00Connection.getDataSet("select sum(isnull(DepreciationAmt,0)) as accumDepreAmt from m21RentalItemDepreciationTransaction where AssetID=N'" & cls00Regional.String_Filter(pAssetID) & "' and DocType=N'" & pDocType & "' and DepreciationYear=8 ")
                If RowCount(dsTemp) > 0 Then
                    accumDepreAmt = Val(GetDsValue(dsTemp, "accumDepreAmt"))

                End If
                cls00Connection.UpdateData("update m21RentalItemDepreciation set AccumDepreAmt8th =" & accumDepreAmt & ",LastDocDate=" & LastDocDate & " where AssetID=N'" & cls00Regional.String_Filter(pAssetID) & "'")
            ElseIf pYear = 9 Then
                dsTemp = cls00Connection.getDataSet("select sum(isnull(DepreciationAmt,0)) as accumDepreAmt from m21RentalItemDepreciationTransaction where AssetID=N'" & cls00Regional.String_Filter(pAssetID) & "' and DocType=N'" & pDocType & "' and DepreciationYear=9 ")
                If RowCount(dsTemp) > 0 Then
                    accumDepreAmt = Val(GetDsValue(dsTemp, "accumDepreAmt"))
                End If
                cls00Connection.UpdateData("update m21RentalItemDepreciation set AccumDepreAmt9th =" & accumDepreAmt & ",LastDocDate=" & LastDocDate & " where AssetID=N'" & cls00Regional.String_Filter(pAssetID) & "'")
            ElseIf pYear = 10 Then
                dsTemp = cls00Connection.getDataSet("select sum(isnull(DepreciationAmt,0)) as accumDepreAmt from m21RentalItemDepreciationTransaction where AssetID=N'" & cls00Regional.String_Filter(pAssetID) & "' and DocType=N'" & pDocType & "' and DepreciationYear=10 ")
                If RowCount(dsTemp) > 0 Then
                    accumDepreAmt = Val(GetDsValue(dsTemp, "accumDepreAmt"))
                End If
                cls00Connection.UpdateData("update m21RentalItemDepreciation set AccumDepreAmt10th =" & accumDepreAmt & ",LastDocDate=" & LastDocDate & " where AssetID=N'" & cls00Regional.String_Filter(pAssetID) & "'")
            End If

            pReCalculateAccumulatedDepreciationAmt_ForAsset = True
            dsTemp.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Function
End Class
