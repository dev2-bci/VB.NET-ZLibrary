Imports MySql.Data.MySqlClient

Public Class z24Service

    Public Function ContractGroup_EXIST(ByVal ContractGroup As String) As Boolean
        ContractGroup_EXIST = False
        If ContractGroup = "" Then Exit Function
        Dim ds As New DataSet
        ds = cls00Connection.getDataSet("select * from m24ContractGroup where ContractGroup='" & cls00Regional.String_Filter(ContractGroup) & "'")
        If RowCount(ds) > 0 Then
            ContractGroup_EXIST = True
        Else
            ContractGroup_EXIST = False
        End If
        ds.Clear()
        ds.Dispose()
    End Function

    Public Function GetJobSubLedger(JorOrder As String) As String
        GetJobSubLedger = ""
        Dim dsTemp As DataSet
        dsTemp = cls00Connection.getDataSet("select Type from m10JobOrder where joborder = '" & cls00Regional.String_Filter(JorOrder) & "'")
        If RowCount(dsTemp) > 0 Then
            Dim dsSubLedger As DataSet
            dsSubLedger = cls00Connection.getDataSet("select * from m01TaskType where Type = '" & cls00Regional.String_Filter(GetDsValue(dsTemp, "Type")) & "' ")
            If RowCount(dsSubLedger) > 0 Then
                GetJobSubLedger = GetDsValue(dsSubLedger, "Subledgercode")
            Else
                GetJobSubLedger = ""
            End If
        End If
    End Function

    Public Function GetJobSubLedgerFromGRN(GRNote As String) As String
        GetJobSubLedgerFromGRN = ""
        Dim dsGrn As DataSet = cls00Connection.getDataSet("SELECT * FROM m14GrnDet where GrNote = '" & cls00Regional.String_Filter(GRNote) & "'")
        If RowCount(dsGrn) <= 0 Then Return ""
        Dim dsTemp As DataSet
        dsTemp = cls00Connection.getDataSet("select Type from m10JobOrder where joborder = '" & cls00Regional.String_Filter(GetDsValue(dsGrn, "JobOrder")) & "'")
        If RowCount(dsTemp) > 0 Then
            Dim dsSubLedger As DataSet
            dsSubLedger = cls00Connection.getDataSet("select * from m01TaskType where Type = '" & cls00Regional.String_Filter(GetDsValue(dsTemp, "Type")) & "' ")
            If RowCount(dsSubLedger) > 0 Then
                GetJobSubLedgerFromGRN = GetDsValue(dsSubLedger, "Subledgercode")
            Else
                GetJobSubLedgerFromGRN = ""
            End If
        End If
    End Function

    Public Function Deletem24ServiceRecordStaff(ByVal pStaffId As String, ByVal pRecordNo As String) As Boolean
        Deletem24ServiceRecordStaff = False

        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT * FROM m24ServiceRecordStaff WHERE StaffId='" & cls00Regional.String_Filter(pStaffId) & "' AND RecordNo='" & cls00Regional.String_Filter(pRecordNo) & "'")
        If RowCount(dsTmp) > 0 Then
            Dim strMsg As String = GetDsValue(dsTmp, "StaffID")
            cls00Connection.UpdateData("DELETE FROM m24ServiceRecordStaff WHERE StaffId='" & cls00Regional.String_Filter(pStaffId) & "' AND RecordNo='" & cls00Regional.String_Filter(pRecordNo) & "'")
            cls00Connection.UpdateData("UPDATE m24ServiceRecord SET IsChangeServStaff=1, LastAddEditDate=GetDate(), LastAddEditStaff='" & cls00Regional.String_Filter(vpStaffId) & "', FlowFrom='ZS', FlowTo='ZS' WHERE RecordNo='" & cls00Regional.String_Filter(pRecordNo) & "'")
            If vpMod0305 = True Then
                Call pDeletem24ServiceRecordStaffWebTablet(pStaffId, pRecordNo)
            End If

            Deletem24ServiceRecordStaff = True
        End If

        dsTmp.Clear()
        dsTmp.Dispose()
    End Function

    Public Function Deletem24ServiceRecordStaff(ByVal pCode As Decimal) As Boolean
        Deletem24ServiceRecordStaff = False

        Dim dsTmp As DataSet = cls00Connection.getDataSet("SELECT * FROM m24ServiceRecordStaff where code=" & pCode)
        If RowCount(dsTmp) > 0 Then
            Dim strMsg As String = GetDsValue(dsTmp, "StaffID")
            If MsgBox("Are you sure to [DELETE] " & strMsg & " ?", MsgBoxStyle.YesNo + MsgBoxStyle.DefaultButton2) = MsgBoxResult.Yes Then
                cls00Connection.UpdateData("DELETE FROM m24ServiceRecordStaff WHERE CODE=" & pCode)
                cls00Connection.UpdateData("UPDATE m24ServiceRecord SET IsChangeServStaff=1, LastAddEditDate=GetDate(), LastAddEditStaff='" & cls00Regional.String_Filter(vpStaffId) & "', FlowFrom='ZS', FlowTo='ZS' WHERE RecordNo='" & cls00Regional.String_Filter(GetDsValue(dsTmp, "RecordNo")) & "'")
                If vpMod0305 = True Then
                    Call pDeletem24ServiceRecordStaffWebTablet(pCode)
                End If
            End If

            Deletem24ServiceRecordStaff = True
        End If

        dsTmp.Clear()
        dsTmp.Dispose()
    End Function

    Private Sub pDeletem24ServiceRecordStaffWebTablet(ByVal pCode As Decimal)
        Try
            cls00Connection.setConnStrMysqlTabletWeb()
            Dim connMySQL As New MySqlConnection(vpConnStrMySQL)
            connMySQL.Open()

            If cls07Maintain.TestConnectionTablet(vpConnStrMySQL) = False Then
                MsgBox("Connection failed! Please check tablet connection setup.")
                Exit Sub
            End If

            Call cls07Maintain.UpdateWebTablet("Delete from wt24ServiceRecordStaff where Code = " & pCode, vpConnStrMySQL)
        Catch ex As Exception
            MsgBox("<z24Service.pDeletem24ServiceRecordStaffWebTablet> " & ex.Message)
        End Try
    End Sub

    Private Sub pDeletem24ServiceRecordStaffWebTablet(ByVal pStaffId As String, ByVal pRecordNo As String)
        Try
            cls00Connection.setConnStrMysqlTabletWeb()
            Dim connMySQL As New MySqlConnection(vpConnStrMySQL)
            connMySQL.Open()

            If cls07Maintain.TestConnectionTablet(vpConnStrMySQL) = False Then
                MsgBox("Connection failed! Please check tablet connection setup.")
                Exit Sub
            End If

            Call cls07Maintain.UpdateWebTablet("Delete from wt24ServiceRecordStaff WHERE StaffId='" & cls00Regional.String_Filter(pStaffId) & "' AND RecordNo='" & cls00Regional.String_Filter(pRecordNo) & "'", vpConnStrMySQL)
        Catch ex As Exception
            MsgBox("<z24Service.pDeletem24ServiceRecordStaffWebTablet> " & ex.Message)
        End Try
    End Sub

    Public Sub SetJobOrderBilledAmount(ByVal pJobOrder As String)
        Try
            Dim dsTotal As DataSet = cls00Connection.getDataSet("SELECT Sum(B.ValueBase) as TotalCreditBase FROM m02Sales A, m02Salesdet B WHERE A.VoucherNumber = B.VoucherNumber AND A.PostStatus = 'P' AND B.JobOrder = '" & cls00Regional.String_Filter(pJobOrder) & "' ")
            If RowCount(dsTotal) > 0 Then
                Dim TotalCreditBase As Decimal = Val(GetDsValue(dsTotal, "TotalCreditBase"))
                cls00Connection.UpdateData("Update m10JobOrder set BilledAmount=" & TotalCreditBase & " where JobOrder='" & cls00Regional.String_Filter(pJobOrder) & "'")
            End If
            dsTotal.Clear()
            dsTotal.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

End Class
