Imports System.Windows.Forms

Public Class z05MI
    Public Function InitSqlCode_MIPOLC(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode_MIPOLC = 0
        Try
            If cls00Connection.UpdateDataZW("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",DOCU_NO) VALUES ('" _
                                      & strSysPrefix & "','" & pSqlField2Value & "','" & Strings.Left(New Random().Next, 12) & "')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSetZW("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode_MIPOLC = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z05MI.InitSqlCode_MI> " & ex.Message)
        End Try
    End Function

    Public Function InitSqlCode_MIDOCU(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode_MIDOCU = 0
        Try
            If cls00Connection.UpdateDataZW("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",DOCU_NO,DOCU_REV) VALUES ('" _
                                      & strSysPrefix & "','" & pSqlField2Value & "','" & Strings.Left(New Random().Next, 12) & "','" & Strings.Left(New Random().Next, 2) & "')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSetZW("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode_MIDOCU = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z05MI.InitSqlCode_MI> " & ex.Message)
        End Try
    End Function

    Public Function InitSqlCode_MIhpclam01(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode_MIhpclam01 = 0
        Try
            If cls00Connection.UpdateDataZW("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",clam_no,docu_no) VALUES ('" _
                                      & strSysPrefix & "','" & pSqlField2Value & "','" & Strings.Left(New Random().Next, 12) & "','" & Strings.Left(New Random().Next, 12) & "')"

            If cls00Connection.UpdateData(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSetZW("SELECT Code FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode_MIhpclam01 = dsTemp.Tables(0).Rows(0)!Code.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z05MI.InitSqlCode_MI> " & ex.Message)
        End Try
    End Function

    Public Function InitSqlCode_FMTO(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode_FMTO = 0
        Try
            If cls00Connection.UpdateDataZW("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ") VALUES ('" _
                                      & strSysPrefix & "','" & pSqlField2Value & "')"

            If cls00Connection.UpdateDataZW(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSetZW("SELECT Entry FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode_FMTO = dsTemp.Tables(0).Rows(0)!Entry.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z05MI.InitSqlCode_FMTO> " & ex.Message)
        End Try
    End Function

    Public Function InitSqlCode_MIDoin(ByVal pSqlTable As String, ByVal pSqlField As String, ByVal pSqlField2 As String, ByVal pSqlField2Value As String, ByVal pConnStr As String) As Integer
        InitSqlCode_MIDoin = 0
        Try
            If cls00Connection.UpdateDataZW("DELETE FROM " & pSqlTable & " WHERE " & pSqlField & " LIKE 'SYS-RANDOM%' AND " & pSqlField2 & "='" & pSqlField2Value & "'", pConnStr) = False Then
                MsgBox("Error occurred in GetCodeBeforeAdd ")
            End If

            Dim strSysPrefix As String = "SYS-RANDOM" & New Random().Next
            Dim strInsert As String = "INSERT INTO " & pSqlTable & "(" & pSqlField & "," & pSqlField2 & ",DOCU_NO,DOCU_REV) VALUES ('" _
                                      & strSysPrefix & "','" & pSqlField2Value & "','" & Strings.Left(New Random().Next, 12) & "','" & Strings.Left(New Random().Next, 2) & "')"

            If cls00Connection.UpdateDataZW(strInsert, pConnStr) = False Then Exit Function

            Dim dsTemp As New DataSet
            dsTemp = cls00Connection.getDataSetZW("SELECT rowid FROM " & pSqlTable & " WHERE " & pSqlField & "='" & strSysPrefix & "' AND " & pSqlField2 & "='" & pSqlField2Value & "' ", pConnStr)
            If dsTemp.Tables(0).Rows.Count <> 1 Then Exit Function

            InitSqlCode_MIDoin = dsTemp.Tables(0).Rows(0)!rowid.ToString

            dsTemp.Clear()
            dsTemp.Dispose()
        Catch ex As Exception
            MsgBox("<z05MI.InitSqlCode_MIDoin> " & ex.Message)
        End Try
    End Function

    ' ******************** Round Function
    Public Function Roud(ByVal testnum As Integer, _
                         ByVal testdec As Integer) As Integer
        Dim kamt As Integer
        On Error GoTo errHandler

        kamt = 10 ^ testdec
        If testnum > 0 Then
            Roud = Int((testnum + 0.500000001 * (1 / kamt)) * kamt) / kamt
        Else
            Roud = Fix((testnum - 0.499999999 * (1 / kamt)) * kamt) / kamt
        End If
        Exit Function
errHandler:
        MsgBox(Err.Number & "  " & Err.Description, , "Function-Roud")
        Roud = testnum
    End Function

    Public Function PRecalculateRecordPolc(ByVal MRdocuf As DataSet) As Boolean
        PRecalculateRecordPolc = False
        If GetDsValue(MRdocuf, "docu_no") = "" Then Exit Function
        Dim UpdateStr As String
        Dim comm_dt As String = " Null ", expiry_dt As String = " NULL "
        If IsDate(GetDsValue(MRdocuf, "comm_dt")) Then
            comm_dt = " Convert(datetime,'" & GetDsValue(MRdocuf, "comm_dt") & "',103)"
        End If
        If IsDate(GetDsValue(MRdocuf, "expiry_dt")) Then
            expiry_dt = " Convert(datetime,'" & GetDsValue(MRdocuf, "expiry_dt") & "',103)"
        End If

        UpdateStr = "UPDATE hppolc01 SET comm_dt=" & comm_dt & ",expiry_dt=" & expiry_dt & ",tsi='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "tsi")) & "' WHERE docu_no='" & GetDsValue(MRdocuf, "docu_no") & "'"
        cls00Connection.UpdateDataZW(UpdateStr)

        UpdateStr = ""

        UpdateStr = "UPDATE hppolc01 SET tsip=(Select sum(tsip) from hpdocu01 WHERE docu_no ='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "' and (d_status='B' or d_status='P')) WHERE docu_no='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "'"
        cls00Connection.UpdateDataZW(UpdateStr)

        UpdateStr = "UPDATE hppolc01 SET packagep=(Select sum(packagep) from hpdocu01 WHERE docu_no ='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "' and (d_status='B' or d_status='P')) WHERE docu_no='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "'"
        cls00Connection.UpdateDataZW(UpdateStr)

        UpdateStr = "UPDATE hppolc01 SET personalp=(Select sum(personalp) from hpdocu01 WHERE docu_no ='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "' and (d_status='B' or d_status='P')) WHERE docu_no='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "'"
        cls00Connection.UpdateDataZW(UpdateStr)

        UpdateStr = "UPDATE hppolc01 SET windowp=(Select sum(windowp) from hpdocu01 WHERE docu_no ='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "' and (d_status='B' or d_status='P')) WHERE docu_no='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "'"
        cls00Connection.UpdateDataZW(UpdateStr)

        UpdateStr = "UPDATE hppolc01 SET passengerp=(Select sum(passengerp) from hpdocu01 WHERE docu_no ='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "' and (d_status='B' or d_status='P')) WHERE docu_no='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "'"
        cls00Connection.UpdateDataZW(UpdateStr)

        UpdateStr = "UPDATE hppolc01 SET othersp=(Select sum(othersp) from hpdocu01 WHERE docu_no ='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "' and (d_status='B' or d_status='P')) WHERE docu_no='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "'"
        cls00Connection.UpdateDataZW(UpdateStr)

        UpdateStr = "UPDATE hppolc01 SET ttlp=(Select sum(ttlp) from hpdocu01 WHERE docu_no ='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "' and (d_status='B' or d_status='P')) WHERE docu_no='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "'"
        cls00Connection.UpdateDataZW(UpdateStr)

        UpdateStr = "UPDATE hppolc01 SET ncd_amt=(Select sum(ncd_amt) from hpdocu01 WHERE docu_no ='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "' and (d_status='B' or d_status='P')) WHERE docu_no='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "'"
        cls00Connection.UpdateDataZW(UpdateStr)

        UpdateStr = "UPDATE hppolc01 SET cd_amt=(Select sum(cd_amt) from hpdocu01 WHERE docu_no ='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "' and (d_status='B' or d_status='P')) WHERE docu_no='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "'"
        cls00Connection.UpdateDataZW(UpdateStr)

        UpdateStr = "UPDATE hppolc01 SET ld_amt=(Select sum(ld_amt) from hpdocu01 WHERE docu_no ='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "' and (d_status='B' or d_status='P')) WHERE docu_no='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "'"
        cls00Connection.UpdateDataZW(UpdateStr)

        UpdateStr = "UPDATE hppolc01 SET qd_amt=(Select sum(qd_amt) from hpdocu01 WHERE docu_no ='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "' and (d_status='B' or d_status='P')) WHERE docu_no='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "'"
        cls00Connection.UpdateDataZW(UpdateStr)

        UpdateStr = "UPDATE hppolc01 SET calcp=(Select sum(calcp) from hpdocu01 WHERE docu_no ='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "' and (d_status='B' or d_status='P')) WHERE docu_no='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "'"
        cls00Connection.UpdateDataZW(UpdateStr)

        UpdateStr = "UPDATE hppolc01 SET commd_amt=(Select sum(commd_amt) from hpdocu01 WHERE docu_no ='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "' and (d_status='B' or d_status='P')) WHERE docu_no='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "'"
        cls00Connection.UpdateDataZW(UpdateStr)

        UpdateStr = "UPDATE hppolc01 SET comma_amt=(Select sum(comma_amt) from hpdocu01 WHERE docu_no ='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "' and (d_status='B' or d_status='P')) WHERE docu_no='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "'"
        cls00Connection.UpdateDataZW(UpdateStr)

        UpdateStr = "UPDATE hppolc01 SET comma_gst=(Select sum(comma_gst) from hpdocu01 WHERE docu_no ='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "' and (d_status='B' or d_status='P')) WHERE docu_no='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "'"
        cls00Connection.UpdateDataZW(UpdateStr)

        UpdateStr = "UPDATE hppolc01 SET gst_amt=(Select sum(gst_amt) from hpdocu01 WHERE docu_no ='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "' and (d_status='B' or d_status='P')) WHERE docu_no='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "'"
        cls00Connection.UpdateDataZW(UpdateStr)

        UpdateStr = "UPDATE hppolc01 SET other_amt=(Select sum(other_amt) from hpdocu01 WHERE docu_no ='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "' and (d_status='B' or d_status='P')) WHERE docu_no='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "'"
        cls00Connection.UpdateDataZW(UpdateStr)

        UpdateStr = "UPDATE hppolc01 SET recvp=(Select sum(recvp) from hpdocu01 WHERE docu_no ='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "' and (d_status='B' or d_status='P')) WHERE docu_no='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "'"
        cls00Connection.UpdateDataZW(UpdateStr)

        UpdateStr = "UPDATE hppolc01 SET comms_amt=(Select sum(comms_amt) from hpdocu01 WHERE docu_no ='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "' and (d_status='B' or d_status='P')) WHERE docu_no='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "'"
        cls00Connection.UpdateDataZW(UpdateStr)

        UpdateStr = "UPDATE hppolc01 SET commh_amt=(Select sum(commh_amt) from hpdocu01 WHERE docu_no ='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "' and (d_status='B' or d_status='P')) WHERE docu_no='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "'"
        cls00Connection.UpdateDataZW(UpdateStr)

        UpdateStr = "UPDATE hppolc01 SET commh_gst=(Select sum(commh_gst) from hpdocu01 WHERE docu_no ='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "' and (d_status='B' or d_status='P')) WHERE docu_no='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "'"
        cls00Connection.UpdateDataZW(UpdateStr)

        UpdateStr = "UPDATE hppolc01 SET payp=(Select sum(payp) from hpdocu01 WHERE docu_no ='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "' and (d_status='B' or d_status='P')) WHERE docu_no='" & cls00Regional.String_Filter(GetDsValue(MRdocuf, "docu_no")) & "'"
        cls00Connection.UpdateDataZW(UpdateStr)
        PRecalculateRecordPolc = True
    End Function

    Public Sub VHP01_HPDORP01_UPDATE(vCHQ_NO As String, _
            vCHQ_DT As Date, _
            vCalendarPeriod As String, _
            vAmount As Double, _
            vModule As String, _
            vRegNo As String, _
            vFrom As String, _
            vIDNo As String, _
            vStaffCode As String, _
            vSource As String, _
            vDocType As String, _
            vJournal_No As String, _
            vDocument_NO As String, _
            vDocument_Rev As String, _
            vTypeX As String, _
            vAction As String)

        Dim vRsStr As String

        Try
            vDocument_Rev = Right(vDocument_NO, cls00DbSchema.m00FieldsizeZW("HPDORP01", "DocumentRev"))
            Dim arrDocumentNo() As String = vDocument_NO.Split("-")
            If arrDocumentNo.Length > 1 Then
                vDocument_NO = ""
                For i = 0 To arrDocumentNo.Length - 2
                    If vDocument_NO.Length = 0 Then
                        vDocument_NO = vDocument_NO & arrDocumentNo(i)
                    Else
                        vDocument_NO = vDocument_NO & "-" & arrDocumentNo(i)
                    End If
                Next
                vDocument_NO = vDocument_NO.Trim()
            End If
            vDocument_NO = Left(vDocument_NO, cls00DbSchema.m00FieldsizeZW("HPDORP01", "DocumentNo"))

            vRegNo = Left(vRegNo, 15)
            If vAction = "R" Then
                vRsStr = "DELETE FROM HPDORP01 " &
                            "WHERE JOURNAL_NO = '" & vJournal_No & "' AND " &
                            "SOURCE = 'ZA'"
            Else
                vRsStr = "INSERT INTO HPDORP01 " &
                           "(ChequeNo, " &
                            "ChequeDate, " &
                            "ChequeAmount, " &
                            "[Module], " &
                            "RegNo, " &
                            "[From], " &
                            "IDNo, " &
                            "StaffCode, " &
                            "Source, " &
                            "DocType, " &
                            "Journal_No, " &
                            "DocumentNo, " &
                            "DocumentRev, " &
                            "ENTRY_NO, " &
                            "TypeX, " &
                            "Status,CalendarPeriod) VALUES "

                vRsStr = vRsStr & "('" & vCHQ_NO & "" & "'," &
                                  " CONVERT(smalldatetime, '" & vCHQ_DT & "', 103)," &
                                  " " & vAmount & "," &
                                  " '" & vModule & "" & "'," &
                                  " '" & vRegNo & "'," &
                                  " '" & cls00Regional.String_Filter(Left(vFrom, 40)) & "'," &
                                  " '" & vIDNo & "'," &
                                  " '" & vStaffCode & "" & "'," &
                                  " '" & vSource & "" & "'," &
                                  " '" & vDocType & "" & "'," &
                                  " '" & vJournal_No & "" & "'," &
                                  " '" & vDocument_NO & "" & "'," &
                                  " '" & vDocument_Rev & "" & "'," &
                                  " '" & cls00DocControl.zDocControl_Add2("ZS" & Format(Today, "yy")) & "'," &
                                  " '" & vTypeX & "" & "'," &
                                  " 'O','" & vCalendarPeriod & "')"
            End If

            cls00Connection.UpdateData(vRsStr, vpConnStrZW)
            Call VHP01_HPDOCU01_UpdateInsureDPaid(vDocument_NO, vDocument_Rev)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub VHP01_HPPRRP01_UPDATE(vCHQ_NO As String,
            vCHQ_DT As Date,
            vCalendarPeriod As String,
            vAmount As Double,
            vModule As String,
            vRegNo As String,
            vFrom As String,
            vIDNo As String,
            vStaffCode As String,
            vSource As String,
            vDocType As String,
            vJournal_No As String,
            vDocument_NO As String,
            vDocument_Rev As String,
            vTypeX As String,
            vAction As String)

        Dim vRsStr As String

        Try
            If vAction = "R" Then
                vAmount = -vAmount
            End If

            vDocument_Rev = Right(vDocument_NO, cls00DbSchema.m00FieldsizeZW("HPPRRP01", "DocumentRev"))
            Dim arrDocumentNo() As String = vDocument_NO.Split("-")
            If arrDocumentNo.Length > 1 Then
                vDocument_NO = ""
                For i = 0 To arrDocumentNo.Length - 2
                    If vDocument_NO.Length = 0 Then
                        vDocument_NO = vDocument_NO & arrDocumentNo(i)
                    Else
                        vDocument_NO = vDocument_NO & "-" & arrDocumentNo(i)
                    End If
                Next
                vDocument_NO = vDocument_NO.Trim()
            End If
            vDocument_NO = Left(vDocument_NO, cls00DbSchema.m00FieldsizeZW("HPPRRP01", "DocumentNo"))

            vRegNo = Left(vRegNo, 15)

            If vAction = "R" Then
                vRsStr = "DELETE FROM HPPRRP01 " & _
                            "WHERE JOURNAL_NO = '" & vJournal_No & "' AND " & _
                            "SOURCE = 'ZA'"
            Else
                vRsStr = "INSERT INTO HPPRRP01 " & _
                           "(ChequeNo, " & _
                            "ChequeDate, " & _
                            "ChequeAmount, " & _
                            "[Module], " & _
                            "RegNo, " & _
                            "[From], " & _
                            "IDNo, " & _
                            "StaffCode, " & _
                            "Source, " & _
                            "DocType, " & _
                            "Journal_No, " & _
                            "DocumentNo, " & _
                            "DocumentRev, " & _
                            "ENTRY_NO, " & _
                            "TypeX, " & _
                            "Status,CalendarPeriod) VALUES "

                vRsStr = vRsStr & "('" & vCHQ_NO & "" & "'," & _
                                  " CONVERT(smalldatetime, '" & vCHQ_DT & "', 103)," & _
                                  " " & vAmount & "," & _
                                  " '" & vModule & "" & "'," & _
                                  " '" & vRegNo & "'," & _
                                  " '" & cls00Regional.String_Filter(Left(vFrom, 40)) & "'," & _
                                  " '" & vIDNo & "'," & _
                                  " '" & vStaffCode & "" & "'," & _
                                  " '" & vSource & "" & "'," & _
                                  " '" & vDocType & "" & "'," & _
                                  " '" & vJournal_No & "" & "'," & _
                                  " '" & vDocument_NO & "" & "'," & _
                                  " '" & vDocument_Rev & "" & "'," & _
                                  " '" & cls00DocControl.zDocControl_Add2("ZS" & Format(Today, "yy")) & "'," & _
                                  " '" & vTypeX & "" & "'," & _
                                  " 'O','" & vCalendarPeriod & "')"
            End If

            cls00Connection.UpdateData(vRsStr, vpConnStrZW)
            Call VHP01_HPDOCU01_UpdateInsureRPaid(vDocument_NO, vDocument_Rev)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Private Sub VHP01_HPDOCU01_UpdateInsureDPaid(ByVal vDocu_no As String, ByVal vDocu_rev As String)

        Try
            'Total Receive - Total Paid
            'Dim vTempSql As String, vRecv As Double, vPaid As Double
            Dim vTempSql As String, vRecv As Double, vPaid As Double, vSales As Double
            Dim vRsTemp As DataSet
            vRsTemp = New DataSet

            vRsTemp = cls00Connection.getDataSet("(SELECT SUM(ChequeAmount) as vRecv FROM HPDORP01 WHERE HPDORP01.DocumentNo = '" & vDocu_no & "' and " & _
            "HPDORP01.DocumentRev = '" & vDocu_rev & "' and HPDORP01.status = 'O' and HPDORP01.typex = 'R' ) ", vpConnStrZW)
            If RowCount(vRsTemp) <= 0 Then
                vRecv = 0
            Else
                vRecv = Val(GetDsValue(vRsTemp, "vRecv"))
            End If

            vRsTemp = cls00Connection.getDataSet("(SELECT SUM(ChequeAmount) as vSales FROM HPDORP01 WHERE HPDORP01.DocumentNo = '" & vDocu_no & "' and " & _
            "HPDORP01.DocumentRev = '" & vDocu_rev & "' and HPDORP01.status = 'O' and HPDORP01.typex = 'S' ) ", vpConnStrZW)
            If RowCount(vRsTemp) <= 0 Then
                vSales = 0
            Else
                vSales = Val(GetDsValue(vRsTemp, "vSales"))
            End If

            vRsTemp = cls00Connection.getDataSet("(SELECT SUM(ChequeAmount) as vPaid FROM HPDORP01 WHERE HPDORP01.DocumentNo = '" & vDocu_no & "' and " & _
            "HPDORP01.DocumentRev = '" & vDocu_rev & "' and HPDORP01.status = 'O' and HPDORP01.typex = 'P' ) ", vpConnStrZW)
            If RowCount(vRsTemp) <= 0 Then
                vPaid = 0
            Else
                vPaid = Val(GetDsValue(vRsTemp, "vPaid"))
            End If

            vTempSql = "UPDATE HPDOCU01 SET InsPremPaid = " & ((vRecv + vSales) - vPaid) & " " & _
            "WHERE docu_no = '" & vDocu_no & "' and docu_rev = '" & vDocu_rev & "'"
            cls00Connection.UpdateData(vTempSql, vpConnStrZW)

        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Private Sub VHP01_HPDOCU01_UpdateInsureRPaid(ByVal vDocu_no As String, ByVal vDocu_rev As String)

        Try
            'Total Paid - Total Receive
            Dim vTempSql As String, vRecv As Double, vPaid As Double
            Dim vRsTemp As DataSet
            vRsTemp = New DataSet

            vRsTemp = cls00Connection.getDataSet("(SELECT SUM(ChequeAmount) as vPaid FROM HPPRRP01 WHERE HPPRRP01.DocumentNo = '" & vDocu_no & "' and HPPRRP01.DocumentRev = '" & vDocu_rev & "' and HPPRRP01.status = 'O' and HPPRRP01.typex = 'P') ", vpConnStrZW)
            If RowCount(vRsTemp) <= 0 Then
                vPaid = 0
            Else
                vPaid = Val(GetDsValue(vRsTemp, "vPaid"))
            End If

            vRsTemp = cls00Connection.getDataSet("(SELECT SUM(ChequeAmount) as vRecv FROM HPPRRP01 WHERE HPPRRP01.DocumentNo = '" & vDocu_no & "' and HPPRRP01.DocumentRev = '" & vDocu_rev & "' and HPPRRP01.status = 'O' and HPPRRP01.typex = 'R') ", vpConnStrZW)
            If RowCount(vRsTemp) <= 0 Then
                vRecv = 0
            Else
                vRecv = Val(GetDsValue(vRsTemp, "vRecv"))
            End If

            vTempSql = "UPDATE HPDOCU01 SET PAIDOUT = " & (vPaid - vRecv) & "WHERE docu_no = '" & vDocu_no & "' and docu_rev = '" & vDocu_rev & "'"
            cls00Connection.UpdateData(vTempSql, vpConnStrZW)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    'finish
    Public Function pMI_Update_GenerateSalesAndPayable(ByVal pCode As String, ByVal pInvDate As String, ByVal pPayDate As String) As Boolean
        pMI_Update_GenerateSalesAndPayable = False
        Dim DsTemp As New DataSet
        DsTemp = cls00Connection.getDataSetZW("select * from hpdocu01 where code=" & pCode)
        Dim ds As New DataSet
        Dim ContactType As String, CustCode As String, CustName As String, VOUCHERNUMBER As String
        Dim DueDate As Date, intSqlCode As Integer, intSqlCodeDetail As Integer
        Dim RefType As String, UNITPRICE As Double, Description As String
        Dim BB1 As Double = 0
        If GetDsValue(DsTemp, "InclGST") = "Y" Then
            BB1 = Val(GetDsValue(DsTemp, "comma_amt")) - Val(GetDsValue(DsTemp, "comma_gst"))
        Else
            BB1 = Val(GetDsValue(DsTemp, "comma_amt"))
        End If

        'Debtor
        intSqlCode = cls02Sales.InitSqlCode("m02Sales", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
        If intSqlCode <> 0 Then
            If DBSetNull2Zero("m02Sales", "code", intSqlCode) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
            VOUCHERNUMBER = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev") & ":AR1"
            If BB1 + Val(GetDsValue(DsTemp, "comma_gst")) = 0 Then
                CustCode = GetDsValue(DsTemp, "ins_ic_no")
                ds = cls00Connection.getDataSetZW88("select name,LOCAL from hphire88 where ic_no='" & cls00Regional.String_Filter(CustCode) & "'")
                ContactType = IIf(UCase(GetDsValue(ds, "LOCAL")) = "C", "COMPANY", "PERSON")
                CustName = GetDsValue(ds, "NAME")
            Else
                CustCode = GetDsValue(DsTemp, "ins_agents")
                ds = cls00Connection.getDataSetZW88("SELECT name FROM hpdssb88 WHERE code='" & cls00Regional.String_Filter(CustCode) & "'")
                ContactType = "COMPANY"
                CustName = GetDsValue(ds, "NAME")
            End If
            Description = "INSURANCE DEBTOR VS SUBAGENT CONTRA DOCUMENT"
            DueDate = DateSerial(DateAndTime.Year(CDate(GetDsValue(DsTemp, "Docu_dt"))), DateAndTime.Month(CDate(GetDsValue(DsTemp, "Docu_dt"))), DateAndTime.Day(CDate(GetDsValue(DsTemp, "Docu_dt"))) + 0)
            'HEADER
            'Terence
            If GSPostAccUsingManualDate Then
                If cls02Sales.pSalesHeader_InsertRecords(VOUCHERNUMBER, GetDsValue(DsTemp, "Cal_Period"), "", "", CDate(pInvDate), CDate(DueDate), ContactType, CustCode, CustName, "", 0, "", "", GetDsValue(DsTemp, "ins_reg_no") & " - " & GetDsValue(DsTemp, "ins_reg_rev"), "", "", vppCurrAr, 1, "", Description, vpStaffId, vpStaffId, "", "", vppZMILedgerInsContra, "", "", 0, "10", 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, "", "", "", "", "", 0, 1, "", "", 0, 0, 0, 0, "", "", "", "N", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", 0, intSqlCode) = False Then
                    MsgBox("Generate Sales Header Error!")
                End If
            Else
                If cls02Sales.pSalesHeader_InsertRecords(VOUCHERNUMBER, GetDsValue(DsTemp, "Cal_Period"), "", "", CDate(GetDsValue(DsTemp, "Docu_dt")), CDate(DueDate), ContactType, CustCode, CustName, "", 0, "", "", GetDsValue(DsTemp, "ins_reg_no") & " - " & GetDsValue(DsTemp, "ins_reg_rev"), "", "", vppCurrAr, 1, "", Description, vpStaffId, vpStaffId, "", "", vppZMILedgerInsContra, "", "", 0, "10", 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, "", "", "", "", "", 0, 1, "", "", 0, 0, 0, 0, "", "", "", "N", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", 0, intSqlCode) = False Then
                    MsgBox("Generate Sales Header Error!")
                End If
            End If

            cls00Connection.UpdateData("update m02Sales set WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', source='ZWID' , SOURCEREF='" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev") & "' ,SOURCESQLID='" & GetDsValue(DsTemp, "CODE") & "'  WHERE CODE=" & intSqlCode)

            ' AR Insurance Debtor   DETAIL
            intSqlCodeDetail = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
            If intSqlCodeDetail <> 0 Then
                If DBSetNull2Zero("m02SalesDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
                RefType = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev")
                UNITPRICE = -1 * Val(GetDsValue(DsTemp, "recvp"))
                Description = "INSURANCE DEBTOR NETT DUE IN"
                If cls02Sales.pSalesDetails_InsertRecords(0, VOUCHERNUMBER, "", "DIST", vppZMILedgerAR, "", "", RefType, "NA", 0, 1, vppCurrAr, 1, "", UNITPRICE, UNITPRICE, 0, UNITPRICE, 0, 0, UNITPRICE, UNITPRICE, 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, Now, vpStaffId, 0, intSqlCodeDetail) = False Then
                    MsgBox("Generate Sales Detail Error!")
                End If
            End If
            ' AP SubAgent  DETAIL
            intSqlCodeDetail = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
            If intSqlCodeDetail <> 0 Then
                If DBSetNull2Zero("m02SalesDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
                RefType = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev")
                UNITPRICE = -1 * (BB1 + Val(GetDsValue(DsTemp, "comma_gst")))
                Description = "INSURANCE SUB AGENT COMMISSION CONTRA - MOVE TO AP"
                If cls02Sales.pSalesDetails_InsertRecords(0, VOUCHERNUMBER, "", "DIST", vppZMILedgerSubAgentContra, "", "", RefType, "NA", 0, 1, vppCurrAr, 1, "", UNITPRICE, UNITPRICE, 0, UNITPRICE, 0, 0, UNITPRICE, UNITPRICE, 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, Now, vpStaffId, 0, intSqlCodeDetail) = False Then
                    MsgBox("Generate Sales Detail Error!")
                End If
            End If
            ' Insurance Document Contra
            intSqlCodeDetail = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
            If intSqlCodeDetail <> 0 Then
                If DBSetNull2Zero("m02SalesDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
                RefType = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev")
                '[/jiancheng] 20131105 ST201311-015
                UNITPRICE = Val(GetDsValue(DsTemp, "recvp")) + (BB1 + Val(GetDsValue(DsTemp, "comma_gst")))
                'UNITPRICE = CDec(Val(GetDsValue(DsTemp, "recvp"))) + CDec(Val(GetDsValue(DsTemp, "commd_amt"))) - CDec(Val(GetDsValue(DsTemp, "other_amt"))) + CDec(Val(GetDsValue(DsTemp, "comma_amt")))
                '[jiancheng/] 20131105 ST201311-015
                Description = "INSURANCE DOCUMENT CONTRA CONTROL"
                If cls02Sales.pSalesDetails_InsertRecords(0, VOUCHERNUMBER, "", "DIST", vppZMILedgerInsContra, "", "", RefType, "NA", 0, 1, vppCurrAr, 1, "", UNITPRICE, UNITPRICE, 0, UNITPRICE, 0, 0, UNITPRICE, UNITPRICE, 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, Now, vpStaffId, 0, intSqlCodeDetail) = False Then
                    MsgBox("Generate Sales Detail Error!")
                End If
            End If
            ''[/jiancheng] 20131105 ST201311-015
            ''Direct Discount Given
            'intSqlCodeDetail = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
            'If intSqlCodeDetail <> 0 Then
            '    If DBSetNull2Zero("m02SalesDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
            '    RefType = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev")
            '    UNITPRICE = -1 * Val(GetDsValue(DsTemp, "commd_amt"))
            '    Description = "Direct Discount Given"
            '    If cls02Sales.pSalesDetails_InsertRecords(VOUCHERNUMBER, "", "DIST", vppZMILedgerInsCogAdd, "", "", RefType, "NA", 0, 1, vppCurrAr, 1, "", UNITPRICE, UNITPRICE, 0, UNITPRICE, 0, 0, UNITPRICE, UNITPRICE, 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, Now, vpStaffId, 0, intSqlCodeDetail) = False Then
            '        MsgBox("Generate Sales Detail Error!")
            '    End If
            'End If
            '' Additional Charges Collected
            'intSqlCodeDetail = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
            'If intSqlCodeDetail <> 0 Then
            '    If DBSetNull2Zero("m02SalesDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
            '    RefType = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev")
            '    UNITPRICE = Val(GetDsValue(DsTemp, "other_amt"))
            '    Description = "Additional Charges Collected"
            '    If cls02Sales.pSalesDetails_InsertRecords(VOUCHERNUMBER, "", "DIST", vppZMILedgerInsSlsAddinc, "", "", RefType, "NA", 0, 1, vppCurrAr, 1, "", UNITPRICE, UNITPRICE, 0, UNITPRICE, 0, 0, UNITPRICE, UNITPRICE, 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, Now, vpStaffId, 0, intSqlCodeDetail) = False Then
            '        MsgBox("Generate Sales Detail Error!")
            '    End If
            'End If
            ''[jiancheng/] 20131105 ST201311-015
            Call cls02Sales.UpdateHeaderBASE_GST(VOUCHERNUMBER)
            Call cls02GL.UpdateHeader(VOUCHERNUMBER, "ARIN")
            Call pUpdateARIN(VOUCHERNUMBER, "U")
        End If


        'Creditor
        If (BB1 + Val(GetDsValue(DsTemp, "comma_gst"))) <> 0 Then
            intSqlCode = cls02Payable.InitSqlCode("m02Payable", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
            If intSqlCode <> 0 Then
                If DBSetNull2Zero("m02Payable", "code", intSqlCode) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
                VOUCHERNUMBER = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev") & ":AP2"
                CustCode = GetDsValue(DsTemp, "ins_agents")
                ds = cls00Connection.getDataSetZW88("SELECT name FROM hpdssb88 WHERE code='" & cls00Regional.String_Filter(CustCode) & "'")
                ContactType = "COMPANY"
                CustName = GetDsValue(ds, "NAME")
                DueDate = DateSerial(DateAndTime.Year(CDate(GetDsValue(DsTemp, "Docu_dt"))), DateAndTime.Month(CDate(GetDsValue(DsTemp, "Docu_dt"))), DateAndTime.Day(CDate(GetDsValue(DsTemp, "Docu_dt"))) + 0)
                Description = "INSURANCE SUB AGENT COMMISSION CONTRA"

                'HEADER
                'Terence
                If GSPostAccUsingManualDate Then
                    If cls02Payable.pPayableHeader_InsertRecords(VOUCHERNUMBER, GetDsValue(DsTemp, "Cal_Period"), "", CDate(pPayDate), CDate(DueDate), "", ContactType, CustCode, CustName, "", 0, "", "", GetDsValue(DsTemp, "ins_reg_no") & " - " & GetDsValue(DsTemp, "ins_reg_rev"), "", "", 0, vppCurrAp, 1, "", Description, vpStaffId, vpStaffId, vppZMILedgerInsContra, "", "10", 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, "", "", 0, 0, 0, 0, "N", "", "", "", "", "", "", "", "", "", "", "", "", "", "", intSqlCode) = False Then
                        MsgBox("Generate PAYABLE Header Error!")
                    End If
                Else
                    If cls02Payable.pPayableHeader_InsertRecords(VOUCHERNUMBER, GetDsValue(DsTemp, "Cal_Period"), "", CDate(GetDsValue(DsTemp, "Docu_dt")), CDate(DueDate), "", ContactType, CustCode, CustName, "", 0, "", "", GetDsValue(DsTemp, "ins_reg_no") & " - " & GetDsValue(DsTemp, "ins_reg_rev"), "", "", 0, vppCurrAp, 1, "", Description, vpStaffId, vpStaffId, vppZMILedgerInsContra, "", "10", 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, "", "", 0, 0, 0, 0, "N", "", "", "", "", "", "", "", "", "", "", "", "", "", "", intSqlCode) = False Then
                        MsgBox("Generate PAYABLE Header Error!")
                    End If
                End If

                cls00Connection.UpdateData("update m02payable set WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', source='ZWID' , SOURCEREF='" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev") & "' ,SOURCESQLID='" & GetDsValue(DsTemp, "CODE") & "'  WHERE CODE=" & intSqlCode)

                ' AP SubAgent   DETAIL
                intSqlCodeDetail = cls02Payable.InitSqlCode("m02PayableDet", "RefType", "StaffId", vpStaffId, vpConnStr)
                If intSqlCodeDetail <> 0 Then
                    If DBSetNull2Zero("m02PayableDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
                    RefType = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev")
                    UNITPRICE = -1 * (BB1 + Val(GetDsValue(DsTemp, "comma_gst")))
                    Description = "INSURANCE SUB AGENT COMMISSION CONTRA - MOVE TO AP"
                    If cls02Payable.pPayableDetails_InsertRecords(VOUCHERNUMBER, "", "", "", "DIST", vppZMILedgerSubAgentContra, "", RefType, "NA", 0, 1, vppCurrAp, 1, "", UNITPRICE, UNITPRICE, 0, UNITPRICE, 0, 0, UNITPRICE, UNITPRICE, 0, 0, Description, "", "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", "", "", "", "", "", vpStaffId, Now, Now, vpStaffId, "", "", intSqlCodeDetail, 0, 0) = False Then
                        MsgBox("Generate PAYABLE Detail Error!")
                    End If
                End If
                ' AP SubAgent Details   DETAIL
                intSqlCodeDetail = cls02Payable.InitSqlCode("m02PayableDet", "RefType", "StaffId", vpStaffId, vpConnStr)
                If intSqlCodeDetail <> 0 Then
                    If DBSetNull2Zero("m02PayableDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
                    RefType = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev")
                    UNITPRICE = BB1 '(Val(GetDsValue(DsTemp, "comma_amt")) + Val(GetDsValue(DsTemp, "comma_gst")))
                    Description = "INSURANCE SUB AGENT COMMISSION INCURRED"
                    If cls02Payable.pPayableDetails_InsertRecords(VOUCHERNUMBER, "", "", "", "DIST", vppZMILedgerSubAgentComm, "", RefType, IIf(Val(GetDsValue(DsTemp, "comma_gst")) = 0, "NA", "SR"), 0, 1, vppCurrAp, 1, "", UNITPRICE, UNITPRICE, 0, UNITPRICE, Val(GetDsValue(DsTemp, "comma_gst")), Val(GetDsValue(DsTemp, "comma_gst")), Val(GetDsValue(DsTemp, "comma_amt")), Val(GetDsValue(DsTemp, "comma_amt")), 0, 0, Description, "", "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", "", "", "", "", "", vpStaffId, Now, Now, vpStaffId, "", "", intSqlCodeDetail, 0, 0) = False Then
                        MsgBox("Generate PAYABLE Detail Error!")
                    End If
                End If

                Call cls02GL.UpdateHeader(VOUCHERNUMBER, "APIN")
                Call pUpdateAP(VOUCHERNUMBER, "U")
            End If
        End If

        'Creditor
        intSqlCode = cls02Payable.InitSqlCode("m02Payable", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
        If intSqlCode <> 0 Then
            If DBSetNull2Zero("m02Payable", "code", intSqlCode) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
            VOUCHERNUMBER = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev") & ":AP1"
            If GetDsValue(DsTemp, "ins_agentd") = "" Then
                CustCode = GetDsValue(DsTemp, "ins_ic_no")
                ds = cls00Connection.getDataSetZW88("select name,LOCAL from hphire88 where ic_no='" & cls00Regional.String_Filter(CustCode) & "'")
                ContactType = IIf(UCase(GetDsValue(ds, "LOCAL")) = "C", "COMPANY", "PERSON")
                CustName = GetDsValue(ds, "NAME")
            Else
                CustCode = GetDsValue(DsTemp, "ins_agentd")
                ds = cls00Connection.getDataSetZW88("select name from hpdssb88 where code='" & cls00Regional.String_Filter(CustCode) & "'")
                ContactType = "COMPANY"
                CustName = GetDsValue(ds, "NAME")
            End If
            Description = "INSURANCE CREDITOR VS INSURANCE COMMISSION CONTRA DOCUMENT"
            DueDate = DateSerial(DateAndTime.Year(CDate(GetDsValue(DsTemp, "Docu_dt"))), DateAndTime.Month(CDate(GetDsValue(DsTemp, "Docu_dt"))), DateAndTime.Day(CDate(GetDsValue(DsTemp, "Docu_dt"))) + 0)
            'HEADER

            'Terence
            If GSPostAccUsingManualDate Then
                If cls02Payable.pPayableHeader_InsertRecords(VOUCHERNUMBER, GetDsValue(DsTemp, "Cal_Period"), "", CDate(pPayDate), CDate(DueDate), "", ContactType, CustCode, CustName, "", 0, "", "", GetDsValue(DsTemp, "ins_reg_no") & " - " & GetDsValue(DsTemp, "ins_reg_rev"), "", "", 0, vppCurrAp, 1, "", Description, vpStaffId, vpStaffId, vppZMILedgerInsContra, "", "10", 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, "", "", 0, 0, 0, 0, "N", "", "", "", "", "", "", "", "", "", "", "", "", "", "", intSqlCode) = False Then
                    MsgBox("Generate PAYABLE Header Error!")
                End If
            Else
                If cls02Payable.pPayableHeader_InsertRecords(VOUCHERNUMBER, GetDsValue(DsTemp, "Cal_Period"), "", CDate(GetDsValue(DsTemp, "Docu_dt")), CDate(DueDate), "", ContactType, CustCode, CustName, "", 0, "", "", GetDsValue(DsTemp, "ins_reg_no") & " - " & GetDsValue(DsTemp, "ins_reg_rev"), "", "", 0, vppCurrAp, 1, "", Description, vpStaffId, vpStaffId, vppZMILedgerInsContra, "", "10", 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, "", "", 0, 0, 0, 0, "N", "", "", "", "", "", "", "", "", "", "", "", "", "", "", intSqlCode) = False Then
                    MsgBox("Generate PAYABLE Header Error!")
                End If
            End If

            cls00Connection.UpdateData("update m02payable set WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', source='ZWID' , SOURCEREF='" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev") & "' ,SOURCESQLID='" & GetDsValue(DsTemp, "CODE") & "'  WHERE CODE=" & intSqlCode)

            ' AP Insurance Creditor   DETAIL
            intSqlCodeDetail = cls02Payable.InitSqlCode("m02PayableDet", "RefType", "StaffId", vpStaffId, vpConnStr)
            If intSqlCodeDetail <> 0 Then
                If DBSetNull2Zero("m02PayableDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
                RefType = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev")
                UNITPRICE = -1 * Val(GetDsValue(DsTemp, "payp"))
                Description = "INSURANCE CREDITOR NETT DUE OUT"
                If cls02Payable.pPayableDetails_InsertRecords(VOUCHERNUMBER, "", "", "", "DIST", vppZMILedgerAP, "", RefType, "NA", 0, 1, vppCurrAp, 1, "", UNITPRICE, UNITPRICE, 0, UNITPRICE, 0, 0, UNITPRICE, UNITPRICE, 0, 0, Description, "", "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", "", "", "", "", "", vpStaffId, Now, Now, vpStaffId, "", "", intSqlCodeDetail, 0, 0) = False Then
                    MsgBox("Generate PAYABLE Detail Error!")
                End If
            End If
            ' AR Agent/InsCo Header   DETAIL
            '[/jiancheng] 20131105 ST201311-015
            intSqlCodeDetail = cls02Payable.InitSqlCode("m02PayableDet", "RefType", "StaffId", vpStaffId, vpConnStr)
            If intSqlCodeDetail <> 0 Then
                If DBSetNull2Zero("m02PayableDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
                RefType = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev")
                UNITPRICE = -1 * (Val(GetDsValue(DsTemp, "commh_amt")) + Val(GetDsValue(DsTemp, "commh_gst")))
                Description = "INSURANCE COMMISSION CONTRA - MOVE TO AR"
                If cls02Payable.pPayableDetails_InsertRecords(VOUCHERNUMBER, "", "", "", "DIST", vppZMILedgerInsCommContra, "", RefType, "NA", 0, 1, vppCurrAp, 1, "", UNITPRICE, UNITPRICE, 0, UNITPRICE, 0, 0, UNITPRICE, UNITPRICE, 0, 0, Description, "", "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", "", "", "", "", "", vpStaffId, Now, Now, vpStaffId, "", "", intSqlCodeDetail, 0, 0) = False Then
                    MsgBox("Generate PAYABLE Detail Error!")
                End If
            End If
            '[jiancheng/] 20131105 ST201311-015
            ' Insurance Document Contr   DETAIL
            intSqlCodeDetail = cls02Payable.InitSqlCode("m02PayableDet", "RefType", "StaffId", vpStaffId, vpConnStr)
            If intSqlCodeDetail <> 0 Then
                If DBSetNull2Zero("m02PayableDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
                RefType = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev")
                '[/jiancheng] 20131105 ST201311-015
                UNITPRICE = Val(GetDsValue(DsTemp, "payp")) + (Val(GetDsValue(DsTemp, "commh_amt")) + Val(GetDsValue(DsTemp, "commh_gst")))
                ' UNITPRICE = Val(GetDsValue(DsTemp, "payp"))
                '[jiancheng/] 20131105 ST201311-015
                Description = "INSURANCE DOCUMENT CONTRA CONTROL"
                If cls02Payable.pPayableDetails_InsertRecords(VOUCHERNUMBER, "", "", "", "DIST", vppZMILedgerInsContra, "", RefType, "NA", 0, 1, vppCurrAp, 1, "", UNITPRICE, UNITPRICE, 0, UNITPRICE, 0, 0, UNITPRICE, UNITPRICE, 0, 0, Description, "", "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", "", "", "", "", "", vpStaffId, Now, Now, vpStaffId, "", "", intSqlCodeDetail, 0, 0) = False Then
                    MsgBox("Generate PAYABLE Detail Error!")
                End If
            End If

            Call cls02GL.UpdateHeader(VOUCHERNUMBER, "APIN")
            Call pUpdateAP(VOUCHERNUMBER, "U")
        End If



        'Debtor
        intSqlCode = cls02Sales.InitSqlCode("m02Sales", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
        If intSqlCode <> 0 Then
            If DBSetNull2Zero("m02Sales", "code", intSqlCode) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
            VOUCHERNUMBER = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev") & ":AR2"
            If GetDsValue(DsTemp, "ins_agentd") = "" Then
                CustCode = GetDsValue(DsTemp, "ins_ic_no")
                ds = cls00Connection.getDataSetZW88("select name,LOCAL from hphire88 where ic_no='" & cls00Regional.String_Filter(CustCode) & "'")
                ContactType = IIf(UCase(GetDsValue(ds, "LOCAL")) = "C", "COMPANY", "PERSON")
                CustName = GetDsValue(ds, "NAME")
            Else
                CustCode = GetDsValue(DsTemp, "ins_agentd")
                ds = cls00Connection.getDataSetZW88("select name from hpdssb88 where code='" & cls00Regional.String_Filter(CustCode) & "'")
                ContactType = "COMPANY"
                CustName = GetDsValue(ds, "NAME")
            End If
            Description = "INSURANCE DOCUMENT CONTRA CONTROL"
            DueDate = DateSerial(DateAndTime.Year(CDate(GetDsValue(DsTemp, "Docu_dt"))), DateAndTime.Month(CDate(GetDsValue(DsTemp, "Docu_dt"))), DateAndTime.Day(CDate(GetDsValue(DsTemp, "Docu_dt"))) + 0)
            'HEADER

            If GSPostAccUsingManualDate Then
                If cls02Sales.pSalesHeader_InsertRecords(VOUCHERNUMBER, GetDsValue(DsTemp, "Cal_Period"), "", "", CDate(pInvDate), DueDate, ContactType, CustCode, CustName, "", 0, "", "", GetDsValue(DsTemp, "ins_reg_no") & " - " & GetDsValue(DsTemp, "ins_reg_rev"), "", "", vppCurrAr, 1, "", Description, vpStaffId, vpStaffId, "", "", vppZMILedgerInsContra, "", "", 0, "10", 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, "", "", "", "", "", 0, 1, "", "", 0, 0, 0, 0, "", "", "", "N", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", 0, intSqlCode) = False Then
                    MsgBox("Generate Sales Header Error!")
                End If
            Else
                If cls02Sales.pSalesHeader_InsertRecords(VOUCHERNUMBER, GetDsValue(DsTemp, "Cal_Period"), "", "", CDate(GetDsValue(DsTemp, "Docu_dt")), DueDate, ContactType, CustCode, CustName, "", 0, "", "", GetDsValue(DsTemp, "ins_reg_no") & " - " & GetDsValue(DsTemp, "ins_reg_rev"), "", "", vppCurrAr, 1, "", Description, vpStaffId, vpStaffId, "", "", vppZMILedgerInsContra, "", "", 0, "10", 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, "", "", "", "", "", 0, 1, "", "", 0, 0, 0, 0, "", "", "", "N", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", 0, intSqlCode) = False Then
                    MsgBox("Generate Sales Header Error!")
                End If
            End If





            cls00Connection.UpdateData("update m02Sales set WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', source='ZWID' , SOURCEREF='" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev") & "' ,SOURCESQLID='" & GetDsValue(DsTemp, "CODE") & "'  WHERE CODE=" & intSqlCode)

            ' AR Agent/InsCo   DETAIL
            intSqlCodeDetail = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
            If intSqlCodeDetail <> 0 Then
                If DBSetNull2Zero("m02SalesDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
                RefType = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev")
                UNITPRICE = -1 * (Val(GetDsValue(DsTemp, "commh_amt")) + Val(GetDsValue(DsTemp, "commh_gst")))
                Description = "INSURANCE COMMISSION CONTRA - MOVE TO AR"
                If cls02Sales.pSalesDetails_InsertRecords(0, VOUCHERNUMBER, "", "DIST", vppZMILedgerInsCommContra, "", "", RefType, "NA", 0, 1, vppCurrAr, 1, "", UNITPRICE, UNITPRICE, 0, UNITPRICE, 0, 0, UNITPRICE, UNITPRICE, 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, Now, vpStaffId, 0, intSqlCodeDetail) = False Then
                    MsgBox("Generate Sales Detail Error!")
                End If
            End If
            ' AR Agent/InsCo Details   DETAIL
            intSqlCodeDetail = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
            If intSqlCodeDetail <> 0 Then
                If DBSetNull2Zero("m02SalesDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
                RefType = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev")
                '[/jiancheng] 20131105 ST201311-015
                UNITPRICE = Val(GetDsValue(DsTemp, "commh_amt")) '(Val(GetDsValue(DsTemp, "commh_amt")) + Val(GetDsValue(DsTemp, "commh_gst")))
                'If vppGstRegNos <> "" Then
                '    UNITPRICE = Val(GetDsValue(DsTemp, "commh_amt")) '(Val(GetDsValue(DsTemp, "commh_amt")) + Val(GetDsValue(DsTemp, "commh_gst")))
                'Else
                '    UNITPRICE = Val(GetDsValue(DsTemp, "commh_amt")) + Val(GetDsValue(DsTemp, "commh_gst"))
                'End If
                '[jiancheng/] 20131105 ST201311-015
                Description = "INSURANCE SALES COMMISSION EARNED"
                If cls02Sales.pSalesDetails_InsertRecords(0, VOUCHERNUMBER, "", "DIST", vppZMILedgerInsSlscomm, "", "", RefType, IIf(Val(GetDsValue(DsTemp, "commh_gst")) = 0, "NA", "SR"), 0, 1, vppCurrAr, 1, "", UNITPRICE, UNITPRICE, 0, UNITPRICE, Val(GetDsValue(DsTemp, "commh_gst")), Val(GetDsValue(DsTemp, "commh_gst")), UNITPRICE, UNITPRICE, 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, Now, vpStaffId, 0, intSqlCodeDetail) = False Then
                    'If cls02Sales.pSalesDetails_InsertRecords(VOUCHERNUMBER, "", "DIST", vppZMILedgerInsSlscomm, "", "", RefType, "NA", 0, 1, vppCurrAr, 1, "", UNITPRICE, UNITPRICE, 0, UNITPRICE, 0, Val(GetDsValue(DsTemp, "commh_gst")), UNITPRICE, UNITPRICE, 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, Now, vpStaffId, 0, intSqlCodeDetail) = False Then
                    MsgBox("Generate Sales Detail Error!")
                End If
            End If

            Dim W As Double = Math.Round(Val(GetDsValue(DsTemp, "recvp")) + (BB1 + Val(GetDsValue(DsTemp, "comma_gst"))), 2)
            Dim X As Double = Math.Round(Val(GetDsValue(DsTemp, "payp")) + (Val(GetDsValue(DsTemp, "commh_amt")) + Val(GetDsValue(DsTemp, "commh_gst"))), 2)
            Dim DirectDiscountGSTTYpe = 0
            If vppDirectDiscountGSTType <> "" Then
                Dim dsTaxType = cls00Connection.getDataSet("SELECT * FROM m01TaxType WHERE 1=1 AND TaxType = '" & vppDirectDiscountGSTType & "'")
                DirectDiscountGSTTYpe = Format2Value(GetDsValue(dsTaxType, "TaxRatePct"))
                dsTaxType.Dispose()
            End If
            Dim E As Double = Math.Round((W - X) * 100 / (100 + Val(DirectDiscountGSTTYpe)), 2)
            Dim F As Double = Math.Round((W - X) - E, 2)
            '[/jiancheng] 20131105 ST201311-015
            If E + F <> 0 Then
                ' AR Agent/InsCo Details   DETAIL
                intSqlCodeDetail = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
                If intSqlCodeDetail <> 0 Then
                    If DBSetNull2Zero("m02SalesDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
                    RefType = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev")
                    UNITPRICE = E
                    If vppOthersChrgGSTType <> "" Then
                        UNITPRICE = UNITPRICE - Format2Value(GetDsValue(DsTemp, "other_amt"))
                    End If
                    Description = "INSURANCE OTHER SERVICES EARNED"
                    '[/jiancheng] 20131121 ST201311-122
                    'If cls02Sales.pSalesDetails_InsertRecords(VOUCHERNUMBER, "", "DIST", vppZMILedgerInsSlsAddinc, "", "", RefType, IIf(F = 0, "NA", "SR"), 0, 1, vppCurrAr, 1, "", UNITPRICE, UNITPRICE, 0, UNITPRICE, F, F, (E + F), (E + F), 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, Now, vpStaffId, 0, intSqlCodeDetail) = False Then
                    If GNgstPct = 0 Then
                        If cls02Sales.pSalesDetails_InsertRecords(0, VOUCHERNUMBER, "", "DIST", vppZMILedgerInsSlsAddinc, "", "", RefType, IIf(F = 0, "NA", "SR"), 0, 1, vppCurrAr, 1, "", cls00Regional.Number_Round(W - X, 2), cls00Regional.Number_Round(W - X, 2), 0, UNITPRICE, F, F, (E + F), (E + F), 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, Now, vpStaffId, 0, intSqlCodeDetail, False, True) = False Then
                            MsgBox("Generate Sales Detail Error!")
                        End If
                    Else
                        'If cls02Sales.pSalesDetails_InsertRecords(0, VOUCHERNUMBER, "", "DIST", vppZMILedgerInsSlsAddinc, "", "", RefType, IIf(F = 0, "NA", "SR"), 0, 1, vppCurrAr, 1, "", UNITPRICE, UNITPRICE, 0, UNITPRICE, F, F, (E + F), (E + F), 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, Now, vpStaffId, 0, intSqlCodeDetail) = False Then
                        If cls02Sales.pSalesDetails_InsertRecords(0, VOUCHERNUMBER, "", "DIST", vppZMILedgerInsSlsAddinc, "", "", RefType, IIf(F = 0, "NA", "SR"), 0, 1, vppCurrAr, 1, "", UNITPRICE, UNITPRICE, 0, UNITPRICE, UNITPRICE * (DirectDiscountGSTTYpe / 100), UNITPRICE * (DirectDiscountGSTTYpe / 100), (UNITPRICE * (1 + DirectDiscountGSTTYpe / 100)), (UNITPRICE * (1 + DirectDiscountGSTTYpe / 100)), 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, Now, vpStaffId, 0, intSqlCodeDetail) = False Then
                            MsgBox("Generate Sales Detail Error!")
                        End If
                    End If
                    Dim OtherChrgGSTRate = 0
                    If vppOthersChrgGSTType <> "" And GNgstPct <> 0 Then
                        Dim dsTaxType = cls00Connection.getDataSet("SELECT * FROM m01TaxType WHERE 1=1 AND TaxType = '" & vppOthersChrgGSTType & "'")
                        OtherChrgGSTRate = Format2Value(GetDsValue(dsTaxType, "TaxRatePct"))
                        dsTaxType.Dispose()
                        Dim OhterChrgs = Format2Value(GetDsValue(DsTemp, "other_amt"))
                        Dim OtherChrgGST = OhterChrgs * (OtherChrgGSTRate / 100)
                        Dim OtherChrgSqlCodeDetail = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
                        If cls02Sales.pSalesDetails_InsertRecords(0, VOUCHERNUMBER, "", "DIST", vppZMILedgerInsSlsAddinc, "", "", RefType, IIf(F = 0, "NA", "SR"), 0, 1, vppCurrAr, 1, "", OhterChrgs, OhterChrgs, 0, OhterChrgs, OtherChrgGST, OtherChrgGST, OhterChrgs + OtherChrgGST, OhterChrgs + OtherChrgGST, 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, Now, vpStaffId, 0, OtherChrgSqlCodeDetail) = False Then
                            MsgBox("Generate Sales Detail Error!")
                        End If
                    End If
                End If
                ' AR Agent/InsCo Details   DETAIL
                intSqlCodeDetail = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
                If intSqlCodeDetail <> 0 Then
                    If DBSetNull2Zero("m02SalesDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
                    RefType = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev")
                    UNITPRICE = -1 * (E + F)
                    Description = "INSURANCE DOCUMENT CONTRA CONTROL"
                    If cls02Sales.pSalesDetails_InsertRecords(0, VOUCHERNUMBER, "", "DIST", vppZMILedgerInsContra, "", "", RefType, "NA", 0, 1, vppCurrAr, 1, "", UNITPRICE, UNITPRICE, 0, UNITPRICE, 0, 0, UNITPRICE, UNITPRICE, 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, Now, vpStaffId, 0, intSqlCodeDetail) = False Then
                        MsgBox("Generate Sales Detail Error!")
                    End If
                End If
            End If
            '[/jiancheng]  20131107  ST201311-015 comm
            'If vppGstRegNos <> "" Then
            '    intSqlCodeDetail = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
            '    If intSqlCodeDetail <> 0 Then
            '        If DBSetNull2Zero("m02SalesDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
            '        RefType = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev")
            '        UNITPRICE = -1 * (E + F)
            '        Description = "INSURANCE DOCUMENT CONTRA CONTROL"
            '        If cls02Sales.pSalesDetails_InsertRecords(VOUCHERNUMBER, "", "DIST", vppZMILedgerInsContra, "", "", RefType, "NA", 0, 1, vppCurrAr, 1, "", UNITPRICE, UNITPRICE, 0, UNITPRICE, Val(GetDsValue(DsTemp, "commh_gst")), 0, UNITPRICE, UNITPRICE, 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, Now, vpStaffId, 0, intSqlCodeDetail, False, True) = False Then
            '            MsgBox("Generate Sales Detail Error!")
            '        End If
            '    End If
            'End If
            '[jiancheng/]  20131107  ST201311-015
            '[jiancheng/] 20131105 ST201311-015
            Call cls02Sales.UpdateHeaderBASE_GST(VOUCHERNUMBER)
            Call cls02GL.UpdateHeader(VOUCHERNUMBER, "ARIN")
            Call pUpdateARIN(VOUCHERNUMBER, "U")
        End If

        ds.Clear() : ds.Dispose()
        DsTemp.Clear() : DsTemp.Dispose()
        pMI_Update_GenerateSalesAndPayable = True
    End Function

    'teckann ST201404-000063
    Public Function pMI_Update_GenerateSalesAndPayableDirectCase(ByVal pCode As String, ByVal pInvDate As String, ByVal pPayDate As String) As Boolean
        pMI_Update_GenerateSalesAndPayableDirectCase = False
        Dim DsTemp As New DataSet
        DsTemp = cls00Connection.getDataSetZW("select * from hpdocu01 where code=" & pCode)
        Dim ds As New DataSet
        Dim ContactType As String, CustCode As String, CustName As String, VOUCHERNUMBER As String
        Dim DueDate As Date, intSqlCode As Integer, intSqlCodeDetail As Integer
        Dim RefType As String, UNITPRICE As Double, Description As String
        Dim BB1 As Double = 0
        If GetDsValue(DsTemp, "InclGST") = "Y" Then
            BB1 = Val(GetDsValue(DsTemp, "comma_amt")) - Val(GetDsValue(DsTemp, "comma_gst"))
        Else
            BB1 = Val(GetDsValue(DsTemp, "comma_amt"))
        End If

        'Debtor
        ' '' ''intSqlCode = cls02Sales.InitSqlCode("m02Sales", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
        ' '' ''If intSqlCode <> 0 Then
        ' '' ''    If DBSetNull2Zero("m02Sales", "code", intSqlCode) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
        ' '' ''    VOUCHERNUMBER = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev") & ":AR1"
        ' '' ''    If BB1 + Val(GetDsValue(DsTemp, "comma_gst")) = 0 Then
        ' '' ''        CustCode = GetDsValue(DsTemp, "ins_ic_no")
        ' '' ''        ds = cls00Connection.getDataSetZW88("select name,LOCAL from hphire88 where ic_no='" & cls00Regional.String_Filter(CustCode) & "'")
        ' '' ''        ContactType = IIf(UCase(GetDsValue(ds, "LOCAL")) = "C", "COMPANY", "PERSON")
        ' '' ''        CustName = GetDsValue(ds, "NAME")
        ' '' ''    Else
        ' '' ''        CustCode = GetDsValue(DsTemp, "ins_agents")
        ' '' ''        ds = cls00Connection.getDataSetZW88("SELECT name FROM hpdssb88 WHERE code='" & cls00Regional.String_Filter(CustCode) & "'")
        ' '' ''        ContactType = "COMPANY"
        ' '' ''        CustName = GetDsValue(ds, "NAME")
        ' '' ''    End If
        ' '' ''    Description = "INSURANCE DEBTOR VS SUBAGENT CONTRA DOCUMENT"
        ' '' ''    DueDate = DateSerial(DateAndTime.Year(CDate(GetDsValue(DsTemp, "Docu_dt"))), DateAndTime.Month(CDate(GetDsValue(DsTemp, "Docu_dt"))), DateAndTime.Day(CDate(GetDsValue(DsTemp, "Docu_dt"))) + 0)
        ' '' ''    'HEADER
        ' '' ''    If cls02Sales.pSalesHeader_InsertRecords(VOUCHERNUMBER, GetDsValue(DsTemp, "Cal_Period"), "", "", CDate(GetDsValue(DsTemp, "Docu_dt")), DueDate, ContactType, CustCode, CustName, "", 0, "", "", GetDsValue(DsTemp, "ins_reg_no") & " - " & GetDsValue(DsTemp, "ins_reg_rev"), "", "", vppCurrAr, 1, "", Description, vpStaffId, vpStaffId, "", "", vppZMILedgerInsContra, "", "", 0, "10", 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, "", "", "", "", "", 0, 1, "", "", 0, 0, 0, 0, "", "", "", "N", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", 0, intSqlCode) = False Then
        ' '' ''        MsgBox("Generate Sales Header Error!")
        ' '' ''    End If
        ' '' ''    cls00Connection.UpdateData("update m02Sales set source='ZWID' , SOURCEREF='" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev") & "' ,SOURCESQLID='" & GetDsValue(DsTemp, "CODE") & "'  WHERE CODE=" & intSqlCode)

        ' '' ''    '' '' '' AR Insurance Debtor   DETAIL
        ' '' ''    ' '' ''intSqlCodeDetail = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
        ' '' ''    ' '' ''If intSqlCodeDetail <> 0 Then
        ' '' ''    ' '' ''    If DBSetNull2Zero("m02SalesDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
        ' '' ''    ' '' ''    RefType = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev")
        ' '' ''    ' '' ''    UNITPRICE = -1 * Val(GetDsValue(DsTemp, "recvp"))
        ' '' ''    ' '' ''    Description = "INSURANCE DEBTOR NETT DUE IN"
        ' '' ''    ' '' ''    If cls02Sales.pSalesDetails_InsertRecords(VOUCHERNUMBER, "", "DIST", vppZMILedgerAR, "", "", RefType, "NA", 0, 1, vppCurrAr, 1, "", UNITPRICE, UNITPRICE, 0, UNITPRICE, 0, 0, UNITPRICE, UNITPRICE, 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, Now, vpStaffId, 0, intSqlCodeDetail) = False Then
        ' '' ''    ' '' ''        MsgBox("Generate Sales Detail Error!")
        ' '' ''    ' '' ''    End If
        ' '' ''    ' '' ''End If
        ' '' ''    ' AP SubAgent  DETAIL
        ' '' ''    ' '' ''intSqlCodeDetail = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
        ' '' ''    ' '' ''If intSqlCodeDetail <> 0 Then
        ' '' ''    ' '' ''    If DBSetNull2Zero("m02SalesDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
        ' '' ''    ' '' ''    RefType = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev")
        ' '' ''    ' '' ''    UNITPRICE = -1 * (BB1 + Val(GetDsValue(DsTemp, "comma_gst")))
        ' '' ''    ' '' ''    Description = "INSURANCE SUB AGENT COMMISSION CONTRA - MOVE TO AP"
        ' '' ''    ' '' ''    If cls02Sales.pSalesDetails_InsertRecords(VOUCHERNUMBER, "", "DIST", vppZMILedgerSubAgentContra, "", "", RefType, "NA", 0, 1, vppCurrAr, 1, "", UNITPRICE, UNITPRICE, 0, UNITPRICE, 0, 0, UNITPRICE, UNITPRICE, 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, Now, vpStaffId, 0, intSqlCodeDetail) = False Then
        ' '' ''    ' '' ''        MsgBox("Generate Sales Detail Error!")
        ' '' ''    ' '' ''    End If
        ' '' ''    ' '' ''End If
        ' '' ''    ' Insurance Document Contra
        ' '' ''    '' ''intSqlCodeDetail = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
        ' '' ''    '' ''If intSqlCodeDetail <> 0 Then
        ' '' ''    '' ''    If DBSetNull2Zero("m02SalesDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
        ' '' ''    '' ''    RefType = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev")
        ' '' ''    '' ''    '[/jiancheng] 20131105 ST201311-015
        ' '' ''    '' ''    UNITPRICE = Val(GetDsValue(DsTemp, "recvp")) + (BB1 + Val(GetDsValue(DsTemp, "comma_gst")))
        ' '' ''    '' ''    'UNITPRICE = CDec(Val(GetDsValue(DsTemp, "recvp"))) + CDec(Val(GetDsValue(DsTemp, "commd_amt"))) - CDec(Val(GetDsValue(DsTemp, "other_amt"))) + CDec(Val(GetDsValue(DsTemp, "comma_amt")))
        ' '' ''    '' ''    '[jiancheng/] 20131105 ST201311-015
        ' '' ''    '' ''    Description = "INSURANCE DOCUMENT CONTRA CONTROL"
        ' '' ''    '' ''    If cls02Sales.pSalesDetails_InsertRecords(VOUCHERNUMBER, "", "DIST", vppZMILedgerInsContra, "", "", RefType, "NA", 0, 1, vppCurrAr, 1, "", UNITPRICE, UNITPRICE, 0, UNITPRICE, 0, 0, UNITPRICE, UNITPRICE, 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, Now, vpStaffId, 0, intSqlCodeDetail) = False Then
        ' '' ''    '' ''        MsgBox("Generate Sales Detail Error!")
        ' '' ''    '' ''    End If
        ' '' ''    '' ''End If

        ' '' ''    Call cls02Sales.UpdateHeaderBASE_GST(VOUCHERNUMBER)
        ' '' ''    Call cls02GL.UpdateHeader(VOUCHERNUMBER, "ARIN")
        ' '' ''    Call pUpdateARIN(VOUCHERNUMBER, "U")
        ' '' ''End If




        'Creditor (withInsuranceCo is ture then source from A or I ) and (WithSubAgent is true then source from A)
        If GetDsValue(DsTemp, "WithSubAgent") = False Or GetDsValue(DsTemp, "ins_d_source") = "A" Then ' A Means Source From SubAgent
            If (BB1 + Val(GetDsValue(DsTemp, "comma_gst"))) <> 0 Then
                intSqlCode = cls02Payable.InitSqlCode("m02Payable", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
                If intSqlCode <> 0 Then
                    If DBSetNull2Zero("m02Payable", "code", intSqlCode) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
                    VOUCHERNUMBER = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev") & ":AP2"
                    CustCode = GetDsValue(DsTemp, "ins_agents")
                    ds = cls00Connection.getDataSetZW88("SELECT name FROM hpdssb88 WHERE code='" & cls00Regional.String_Filter(CustCode) & "'")
                    ContactType = "COMPANY"
                    CustName = GetDsValue(ds, "NAME")
                    DueDate = DateSerial(DateAndTime.Year(CDate(GetDsValue(DsTemp, "Docu_dt"))), DateAndTime.Month(CDate(GetDsValue(DsTemp, "Docu_dt"))), DateAndTime.Day(CDate(GetDsValue(DsTemp, "Docu_dt"))) + 0)
                    Description = "INSURANCE SUB AGENT COMMISSION CONTRA"

                    'HEADER
                    'Terence 
                    If GSPostAccUsingManualDate Then
                        If cls02Payable.pPayableHeader_InsertRecords(VOUCHERNUMBER, GetDsValue(DsTemp, "Cal_Period"), "", CDate(pPayDate), CDate(DueDate), "", ContactType, CustCode, CustName, "", 0, "", "", GetDsValue(DsTemp, "ins_reg_no") & " - " & GetDsValue(DsTemp, "ins_reg_rev"), "", "", 0, vppCurrAp, 1, "", Description, vpStaffId, vpStaffId, vppZMILedgerInsContra, "", "10", 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, "", "", 0, 0, 0, 0, "N", "", "", "", "", "", "", "", "", "", "", "", "", "", "", intSqlCode) = False Then
                            MsgBox("Generate PAYABLE Header Error!")
                        End If
                    Else
                        If cls02Payable.pPayableHeader_InsertRecords(VOUCHERNUMBER, GetDsValue(DsTemp, "Cal_Period"), "", CDate(GetDsValue(DsTemp, "Docu_dt")), CDate(DueDate), "", ContactType, CustCode, CustName, "", 0, "", "", GetDsValue(DsTemp, "ins_reg_no") & " - " & GetDsValue(DsTemp, "ins_reg_rev"), "", "", 0, vppCurrAp, 1, "", Description, vpStaffId, vpStaffId, vppZMILedgerInsContra, "", "10", 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, "", "", 0, 0, 0, 0, "N", "", "", "", "", "", "", "", "", "", "", "", "", "", "", intSqlCode) = False Then
                            MsgBox("Generate PAYABLE Header Error!")
                        End If
                    End If

                    cls00Connection.UpdateData("update m02payable set WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', source='ZWID' , SOURCEREF='" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev") & "' ,SOURCESQLID='" & GetDsValue(DsTemp, "CODE") & "'  WHERE CODE=" & intSqlCode)

                    ' AP SubAgent   DETAIL
                    intSqlCodeDetail = cls02Payable.InitSqlCode("m02PayableDet", "RefType", "StaffId", vpStaffId, vpConnStr)
                    If intSqlCodeDetail <> 0 Then
                        If DBSetNull2Zero("m02PayableDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
                        RefType = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev")
                        UNITPRICE = -1 * (BB1 + Val(GetDsValue(DsTemp, "comma_gst")))
                        Description = "INSURANCE SUB AGENT COMMISSION CONTRA - MOVE TO AP"
                        If cls02Payable.pPayableDetails_InsertRecords(VOUCHERNUMBER, "", "", "", "DIST", vppZMILedgerAR, "", RefType, "NA", 0, 1, vppCurrAp, 1, "", UNITPRICE, UNITPRICE, 0, UNITPRICE, 0, 0, UNITPRICE, UNITPRICE, 0, 0, Description, "", "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", "", "", "", "", "", vpStaffId, Now, Now, vpStaffId, "", "", intSqlCodeDetail, 0, 0) = False Then
                            MsgBox("Generate PAYABLE Detail Error!")
                        End If
                    End If
                    ' AP SubAgent Details   DETAIL
                    intSqlCodeDetail = cls02Payable.InitSqlCode("m02PayableDet", "RefType", "StaffId", vpStaffId, vpConnStr)
                    If intSqlCodeDetail <> 0 Then
                        If DBSetNull2Zero("m02PayableDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
                        RefType = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev")
                        UNITPRICE = BB1 '(Val(GetDsValue(DsTemp, "comma_amt")) + Val(GetDsValue(DsTemp, "comma_gst")))
                        Description = "INSURANCE SUB AGENT COMMISSION INCURRED"
                        If cls02Payable.pPayableDetails_InsertRecords(VOUCHERNUMBER, "", "", "", "DIST", vppZMILedgerSubAgentComm, "", RefType, IIf(Val(GetDsValue(DsTemp, "comma_gst")) = 0, "NA", "SR"), 0, 1, vppCurrAp, 1, "", UNITPRICE, UNITPRICE, 0, UNITPRICE, Val(GetDsValue(DsTemp, "comma_gst")), Val(GetDsValue(DsTemp, "comma_gst")), Val(GetDsValue(DsTemp, "comma_amt")), Val(GetDsValue(DsTemp, "comma_amt")), 0, 0, Description, "", "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", "", "", "", "", "", vpStaffId, Now, Now, vpStaffId, "", "", intSqlCodeDetail, 0, 0) = False Then
                            MsgBox("Generate PAYABLE Detail Error!")
                        End If
                    End If

                    Call cls02GL.UpdateHeader(VOUCHERNUMBER, "APIN")
                    Call pUpdateAP(VOUCHERNUMBER, "U")
                End If
            End If
        End If



        'Creditor
        '' ''intSqlCode = cls02Payable.InitSqlCode("m02Payable", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
        '' ''If intSqlCode <> 0 Then
        '' ''    If DBSetNull2Zero("m02Payable", "code", intSqlCode) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
        '' ''    VOUCHERNUMBER = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev") & ":AP1"
        '' ''    If GetDsValue(DsTemp, "ins_agentd") = "" Then
        '' ''        CustCode = GetDsValue(DsTemp, "ins_ic_no")
        '' ''        ds = cls00Connection.getDataSetZW88("select name,LOCAL from hphire88 where ic_no='" & cls00Regional.String_Filter(CustCode) & "'")
        '' ''        ContactType = IIf(UCase(GetDsValue(ds, "LOCAL")) = "C", "COMPANY", "PERSON")
        '' ''        CustName = GetDsValue(ds, "NAME")
        '' ''    Else
        '' ''        CustCode = GetDsValue(DsTemp, "ins_agentd")
        '' ''        ds = cls00Connection.getDataSetZW88("select name from hpdssb88 where code='" & cls00Regional.String_Filter(CustCode) & "'")
        '' ''        ContactType = "COMPANY"
        '' ''        CustName = GetDsValue(ds, "NAME")
        '' ''    End If
        '' ''    Description = "INSURANCE CREDITOR VS INSURANCE COMMISSION CONTRA DOCUMENT"
        '' ''    DueDate = DateSerial(DateAndTime.Year(CDate(GetDsValue(DsTemp, "Docu_dt"))), DateAndTime.Month(CDate(GetDsValue(DsTemp, "Docu_dt"))), DateAndTime.Day(CDate(GetDsValue(DsTemp, "Docu_dt"))) + 0)
        '' ''    'HEADER
        '' ''    If cls02Payable.pPayableHeader_InsertRecords(VOUCHERNUMBER, GetDsValue(DsTemp, "Cal_Period"), "", CDate(GetDsValue(DsTemp, "Docu_dt")), DueDate, "", ContactType, CustCode, CustName, "", 0, "", "", GetDsValue(DsTemp, "ins_reg_no") & " - " & GetDsValue(DsTemp, "ins_reg_rev"), "", "", 0, vppCurrAp, 1, "", Description, vpStaffId, vpStaffId, vppZMILedgerInsContra, "", "10", 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, "", "", 0, 0, 0, 0, "N", "", "", "", "", "", "", "", "", "", "", "", "", "", "", intSqlCode) = False Then
        '' ''        MsgBox("Generate PAYABLE Header Error!")
        '' ''    End If
        '' ''    cls00Connection.UpdateData("update m02payable set source='ZWID' , SOURCEREF='" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev") & "' ,SOURCESQLID='" & GetDsValue(DsTemp, "CODE") & "'  WHERE CODE=" & intSqlCode)


        '' ''    ' AP Insurance Creditor   DETAIL
        '' ''    intSqlCodeDetail = cls02Payable.InitSqlCode("m02PayableDet", "RefType", "StaffId", vpStaffId, vpConnStr)
        '' ''    If intSqlCodeDetail <> 0 Then
        '' ''        If DBSetNull2Zero("m02PayableDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
        '' ''        RefType = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev")
        '' ''        UNITPRICE = -1 * Val(GetDsValue(DsTemp, "payp"))
        '' ''        Description = "INSURANCE CREDITOR NETT DUE OUT"
        '' ''        If cls02Payable.pPayableDetails_InsertRecords(VOUCHERNUMBER, "", "DIST", vppZMILedgerAP, "", RefType, "NA", 0, 1, vppCurrAp, 1, "", UNITPRICE, UNITPRICE, 0, UNITPRICE, 0, 0, UNITPRICE, UNITPRICE, 0, 0, Description, "", "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", "", "", "", "", "", vpStaffId, Now, Now, vpStaffId, "", "", intSqlCodeDetail) = False Then
        '' ''            MsgBox("Generate PAYABLE Detail Error!")
        '' ''        End If
        '' ''    End If
        '' ''    ' AR Agent/InsCo Header   DETAIL
        '' ''    '[/jiancheng] 20131105 ST201311-015
        '' ''    intSqlCodeDetail = cls02Payable.InitSqlCode("m02PayableDet", "RefType", "StaffId", vpStaffId, vpConnStr)
        '' ''    If intSqlCodeDetail <> 0 Then
        '' ''        If DBSetNull2Zero("m02PayableDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
        '' ''        RefType = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev")
        '' ''        UNITPRICE = -1 * (Val(GetDsValue(DsTemp, "commh_amt")) + Val(GetDsValue(DsTemp, "commh_gst")))
        '' ''        Description = "INSURANCE COMMISSION CONTRA - MOVE TO AR"
        '' ''        If cls02Payable.pPayableDetails_InsertRecords(VOUCHERNUMBER, "", "DIST", vppZMILedgerInsCommContra, "", RefType, "NA", 0, 1, vppCurrAp, 1, "", UNITPRICE, UNITPRICE, 0, UNITPRICE, 0, 0, UNITPRICE, UNITPRICE, 0, 0, Description, "", "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", "", "", "", "", "", vpStaffId, Now, Now, vpStaffId, "", "", intSqlCodeDetail) = False Then
        '' ''            MsgBox("Generate PAYABLE Detail Error!")
        '' ''        End If
        '' ''    End If
        '' ''    '[jiancheng/] 20131105 ST201311-015
        '' ''    ' Insurance Document Contr   DETAIL
        '' ''    intSqlCodeDetail = cls02Payable.InitSqlCode("m02PayableDet", "RefType", "StaffId", vpStaffId, vpConnStr)
        '' ''    If intSqlCodeDetail <> 0 Then
        '' ''        If DBSetNull2Zero("m02PayableDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
        '' ''        RefType = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev")
        '' ''        '[/jiancheng] 20131105 ST201311-015
        '' ''        UNITPRICE = Val(GetDsValue(DsTemp, "payp")) + (Val(GetDsValue(DsTemp, "commh_amt")) + Val(GetDsValue(DsTemp, "commh_gst")))
        '' ''        ' UNITPRICE = Val(GetDsValue(DsTemp, "payp"))
        '' ''        '[jiancheng/] 20131105 ST201311-015
        '' ''        Description = "INSURANCE DOCUMENT CONTRA CONTROL"
        '' ''        If cls02Payable.pPayableDetails_InsertRecords(VOUCHERNUMBER, "", "DIST", vppZMILedgerInsContra, "", RefType, "NA", 0, 1, vppCurrAp, 1, "", UNITPRICE, UNITPRICE, 0, UNITPRICE, 0, 0, UNITPRICE, UNITPRICE, 0, 0, Description, "", "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", "", "", "", "", "", vpStaffId, Now, Now, vpStaffId, "", "", intSqlCodeDetail) = False Then
        '' ''            MsgBox("Generate PAYABLE Detail Error!")
        '' ''        End If
        '' ''    End If

        '' ''    Call cls02GL.UpdateHeader(VOUCHERNUMBER, "APIN")
        '' ''    Call pUpdateAP(VOUCHERNUMBER, "U")
        '' ''End If


        'Debtor
        intSqlCode = cls02Sales.InitSqlCode("m02Sales", "VoucherNumber", "StaffId", vpStaffId, vpConnStr)
        If intSqlCode <> 0 Then
            If DBSetNull2Zero("m02Sales", "code", intSqlCode) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
            VOUCHERNUMBER = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev") & ":AR2"
            If GetDsValue(DsTemp, "ins_agentd") = "" Then
                CustCode = GetDsValue(DsTemp, "ins_ic_no")
                ds = cls00Connection.getDataSetZW88("select name,LOCAL from hphire88 where ic_no='" & cls00Regional.String_Filter(CustCode) & "'")
                ContactType = IIf(UCase(GetDsValue(ds, "LOCAL")) = "C", "COMPANY", "PERSON")
                CustName = GetDsValue(ds, "NAME")
            Else
                CustCode = GetDsValue(DsTemp, "ins_agentd")
                ds = cls00Connection.getDataSetZW88("select name from hpdssb88 where code='" & cls00Regional.String_Filter(CustCode) & "'")
                ContactType = "COMPANY"
                CustName = GetDsValue(ds, "NAME")
            End If
            Description = "INSURANCE DOCUMENT CONTRA CONTROL"
            DueDate = DateSerial(DateAndTime.Year(CDate(GetDsValue(DsTemp, "Docu_dt"))), DateAndTime.Month(CDate(GetDsValue(DsTemp, "Docu_dt"))), DateAndTime.Day(CDate(GetDsValue(DsTemp, "Docu_dt"))) + 0)
            'HEADER

            'Terence
            If GSPostAccUsingManualDate Then
                If cls02Sales.pSalesHeader_InsertRecords(VOUCHERNUMBER, GetDsValue(DsTemp, "Cal_Period"), "", "", CDate(pInvDate), CDate(DueDate), ContactType, CustCode, CustName, "", 0, "", "", GetDsValue(DsTemp, "ins_reg_no") & " - " & GetDsValue(DsTemp, "ins_reg_rev"), "", "", vppCurrAr, 1, "", Description, vpStaffId, vpStaffId, "", "", vppZMILedgerInsContra, "", "", 0, "10", 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, "", "", "", "", "", 0, 1, "", "", 0, 0, 0, 0, "", "", "", "N", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", 0, intSqlCode) = False Then
                    MsgBox("Generate Sales Header Error!")
                End If
            Else
                If cls02Sales.pSalesHeader_InsertRecords(VOUCHERNUMBER, GetDsValue(DsTemp, "Cal_Period"), "", "", CDate(GetDsValue(DsTemp, "Docu_dt")), CDate(DueDate), ContactType, CustCode, CustName, "", 0, "", "", GetDsValue(DsTemp, "ins_reg_no") & " - " & GetDsValue(DsTemp, "ins_reg_rev"), "", "", vppCurrAr, 1, "", Description, vpStaffId, vpStaffId, "", "", vppZMILedgerInsContra, "", "", 0, "10", 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, "", "", "", "", "", 0, 1, "", "", 0, 0, 0, 0, "", "", "", "N", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", 0, intSqlCode) = False Then
                    MsgBox("Generate Sales Header Error!")
                End If
            End If

            cls00Connection.UpdateData("update m02Sales set WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', source='ZWID' , SOURCEREF='" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev") & "' ,SOURCESQLID='" & GetDsValue(DsTemp, "CODE") & "'  WHERE CODE=" & intSqlCode)

            ' AR Agent/InsCo   DETAIL
            '' ''intSqlCodeDetail = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
            '' ''If intSqlCodeDetail <> 0 Then
            '' ''    If DBSetNull2Zero("m02SalesDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
            '' ''    RefType = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev")
            '' ''    UNITPRICE = -1 * (Val(GetDsValue(DsTemp, "commh_amt")) + Val(GetDsValue(DsTemp, "commh_gst")))
            '' ''    Description = "INSURANCE COMMISSION CONTRA - MOVE TO AR"
            '' ''    If cls02Sales.pSalesDetails_InsertRecords(VOUCHERNUMBER, "", "DIST", vppZMILedgerInsCommContra, "", "", RefType, "NA", 0, 1, vppCurrAr, 1, "", UNITPRICE, UNITPRICE, 0, UNITPRICE, 0, 0, UNITPRICE, UNITPRICE, 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, Now, vpStaffId, 0, intSqlCodeDetail) = False Then
            '' ''        MsgBox("Generate Sales Detail Error!")
            '' ''    End If
            '' ''End If
            ' AR Agent/InsCo Details   DETAIL
            intSqlCodeDetail = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
            If intSqlCodeDetail <> 0 Then
                If DBSetNull2Zero("m02SalesDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
                RefType = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev")

                UNITPRICE = Val(GetDsValue(DsTemp, "commh_amt"))

                Description = "INSURANCE SALES COMMISSION EARNED"
                If cls02Sales.pSalesDetails_InsertRecords(0, VOUCHERNUMBER, "", "DIST", vppZMILedgerInsSlscomm, "", "", RefType, IIf(Val(GetDsValue(DsTemp, "commh_gst")) = 0, "NA", "SR"), 0, 1, vppCurrAr, 1, "", UNITPRICE, UNITPRICE, 0, UNITPRICE, Val(GetDsValue(DsTemp, "commh_gst")), Val(GetDsValue(DsTemp, "commh_gst")), UNITPRICE, UNITPRICE, 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, Now, vpStaffId, 0, intSqlCodeDetail) = False Then
                    MsgBox("Generate Sales Detail Error!")
                End If
            End If

            intSqlCodeDetail = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
            If intSqlCodeDetail <> 0 Then
                If DBSetNull2Zero("m02SalesDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
                RefType = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev")

                UNITPRICE = Val(GetDsValue(DsTemp, "commh_amt"))

                'ST201407-000047
                'Description = "Insurance P&L Insurance Commission Earned"  vppLedgerZwheelsMipr
                'If cls02Sales.pSalesDetails_InsertRecords(VOUCHERNUMBER, "", "DIST", vppZMILedgerInsSlscomm, "", "", RefType, IIf(Val(GetDsValue(DsTemp, "commh_gst")) = 0, "NA", "SR"), 0, 1, vppCurrAr, 1, "", UNITPRICE * -1, UNITPRICE * -1, 0, UNITPRICE * -1, Val(GetDsValue(DsTemp, "commh_gst") * -1), Val(GetDsValue(DsTemp, "commh_gst") * -1), UNITPRICE * -1, UNITPRICE * -1, 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, Now, vpStaffId, 0, intSqlCodeDetail) = False Then
                '    MsgBox("Generate Sales Detail Error!")
                'End If
                Description = "Insurance Creditor Due Amount"
                Dim dsCOA = cls00Connection.getDataSet("select * from m02ChartOfAccounts where LedgerCode='" & vppLedgerZwheelsMipr & "'")
                Dim vValueBase = 0.0, vGST = 0.0
                If GetDsValue(dsCOA, "GST").ToUpper = "NA" Then
                    vValueBase = UNITPRICE * -1 + Val(GetDsValue(DsTemp, "commh_gst") * -1) ' Trade Credite include GST
                Else
                    vValueBase = UNITPRICE * -1
                    vGST = Val(GetDsValue(DsTemp, "commh_gst") * -1)
                End If
                If cls02Sales.pSalesDetails_InsertRecords(0, VOUCHERNUMBER, "", "DIST", vppLedgerZwheelsMipr, "", "", RefType, GetDsValue(dsCOA, "GST"), 0, 1, vppCurrAr, 1, "", vValueBase, vValueBase, 0, vValueBase, vGST, vGST, vValueBase, vValueBase, 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, Now, vpStaffId, 0, intSqlCodeDetail) = False Then
                    MsgBox("Generate Sales Detail Error!")
                End If
                dsCOA.Dispose()
            End If

            ' '' ''Dim W As Double = Math.Round(Val(GetDsValue(DsTemp, "recvp")) + (BB1 + Val(GetDsValue(DsTemp, "comma_gst"))), 2)
            ' '' ''Dim X As Double = Math.Round(Val(GetDsValue(DsTemp, "payp")) + (Val(GetDsValue(DsTemp, "commh_amt")) + Val(GetDsValue(DsTemp, "commh_gst"))), 2)
            ' '' ''Dim E As Double = Math.Round((W - X) * 100 / 107, 2)
            ' '' ''Dim F As Double = Math.Round((W - X) - E, 2)

            '''' If E + F <> 0 Then
            ' AR Agent/InsCo Details   DETAIL
            '' '' ''intSqlCodeDetail = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
            '' '' ''If intSqlCodeDetail <> 0 Then
            '' '' ''    If DBSetNull2Zero("m02SalesDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
            '' '' ''    RefType = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev")
            '' '' ''    UNITPRICE = E
            '' '' ''    Description = "INSURANCE OTHER SERVICES EARNED"

            '' '' ''    If GNgstPct = 0 Then
            '' '' ''        If cls02Sales.pSalesDetails_InsertRecords(VOUCHERNUMBER, "", "DIST", vppZMILedgerInsSlsAddinc, "", "", RefType, IIf(F = 0, "NA", "SR"), 0, 1, vppCurrAr, 1, "", cls00Regional.Number_Round(W - X, 2), cls00Regional.Number_Round(W - X, 2), 0, UNITPRICE, F, F, (E + F), (E + F), 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, Now, vpStaffId, 0, intSqlCodeDetail, False, True) = False Then
            '' '' ''            MsgBox("Generate Sales Detail Error!")
            '' '' ''        End If
            '' '' ''    Else
            '' '' ''        If cls02Sales.pSalesDetails_InsertRecords(VOUCHERNUMBER, "", "DIST", vppZMILedgerInsSlsAddinc, "", "", RefType, IIf(F = 0, "NA", "SR"), 0, 1, vppCurrAr, 1, "", UNITPRICE, UNITPRICE, 0, UNITPRICE, F, F, (E + F), (E + F), 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, Now, vpStaffId, 0, intSqlCodeDetail) = False Then
            '' '' ''            MsgBox("Generate Sales Detail Error!")
            '' '' ''        End If
            '' '' ''    End If

            '' '' ''End If
            ' AR Agent/InsCo Details   DETAIL
            ' '' ''intSqlCodeDetail = cls02Sales.InitSqlCode("m02SalesDet", "RefType", "StaffId", vpStaffId, vpConnStr)
            ' '' ''If intSqlCodeDetail <> 0 Then
            ' '' ''    If DBSetNull2Zero("m02SalesDet", "code", intSqlCodeDetail) = False Then MsgBox("SET DB NULL TO 0 ERROR!")
            ' '' ''    RefType = "ZWID:" & GetDsValue(DsTemp, "Docu_no") & ":" & GetDsValue(DsTemp, "docu_rev")
            ' '' ''    UNITPRICE = -1 * (E + F)
            ' '' ''    Description = "INSURANCE DOCUMENT CONTRA CONTROL"
            ' '' ''    If cls02Sales.pSalesDetails_InsertRecords(VOUCHERNUMBER, "", "DIST", vppZMILedgerInsContra, "", "", RefType, "NA", 0, 1, vppCurrAr, 1, "", UNITPRICE, UNITPRICE, 0, UNITPRICE, 0, 0, UNITPRICE, UNITPRICE, 0, 0, Description, "", "", "", "", "", 0, 0, "", "", "", "", "", "", "", "", 0, 0, 0, 0, 0, 0, 0, 0, "", vpStaffId, Now, Now, vpStaffId, 0, intSqlCodeDetail) = False Then
            ' '' ''        MsgBox("Generate Sales Detail Error!")
            ' '' ''    End If
            ' '' ''End If
            '''''End If

            Call cls02Sales.UpdateHeaderBASE_GST(VOUCHERNUMBER)
            Call cls02GL.UpdateHeader(VOUCHERNUMBER, "ARIN")
            Call pUpdateARIN(VOUCHERNUMBER, "U")
        End If

        ds.Clear() : ds.Dispose()
        DsTemp.Clear() : DsTemp.Dispose()
        pMI_Update_GenerateSalesAndPayableDirectCase = True
    End Function
    'finish
    Public Function pMI_Reverse_DeleteSalesAndPayable(ByVal pCode As String) As Boolean
        pMI_Reverse_DeleteSalesAndPayable = False
        Dim DsTemp As New DataSet
        DsTemp = cls00Connection.getDataSetZW("select * from hpdocu01 where code=" & pCode)
        Dim ds As New DataSet
        If cls00Regional.Period_APLOCK(Val(GetDsValue(DsTemp, "Cal_Period"))).ToUpper.Equals("Y") Then
            MsgBox(GetDsValue(DsTemp, "Cal_Period") & " IS LOCKED!")
            Exit Function
        End If
        If cls00Regional.Period_APLOCK(Val(GetDsValue(DsTemp, "Cal_Period"))).ToUpper.Equals("Y") Then
            MsgBox(GetDsValue(DsTemp, "Cal_Period") & " IS LOCKED!")
            Exit Function
        End If
        ds = cls00Connection.getDataSet("select * from m02sales where source='ZWID' and SOURCESQLID='" & GetDsValue(DsTemp, "CODE") & "' and  GLSTATUS<>'O' ")
        If RowCount(ds) > 0 Then
            MsgBox("Reverse Not Allowed ! Document : " & GetDsValue(ds, "vouchernumber") & " is already GOGL !", vbCritical)
            Exit Function
        End If
        ds.Clear()
        ds = cls00Connection.getDataSet("select * from m02payable where source='ZWID' and SOURCESQLID='" & GetDsValue(DsTemp, "CODE") & "' and  GLSTATUS<>'O'  ")
        If RowCount(ds) > 0 Then
            MsgBox("Reverse Not Allowed ! Document : " & GetDsValue(ds, "vouchernumber") & " is already GOGL !", vbCritical)
            Exit Function
        End If
        ds.Clear()
        ds = cls00Connection.getDataSet("select * from m02sales where source='ZWID' and SOURCESQLID='" & GetDsValue(DsTemp, "CODE") & "'   ")
        For i = 0 To RowCount(ds) - 1
            cls00Connection.UpdateData("delete from m02salesdet where vouchernumber='" & cls00Regional.String_Filter(GetDsValue(ds, "vouchernumber", i)) & "'", vpRecordsAffected, vpConnStr)
            cls00Connection.UpdateData("delete from m02sales where vouchernumber='" & cls00Regional.String_Filter(GetDsValue(ds, "vouchernumber", i)) & "'", vpRecordsAffected, vpConnStr)
        Next i
        ds.Clear()
        ds = cls00Connection.getDataSet("select * from m02payable where source='ZWID' and SOURCESQLID='" & GetDsValue(DsTemp, "CODE") & "'   ")
        For i = 0 To RowCount(ds) - 1
            cls00Connection.UpdateData("delete from m02payabledet where vouchernumber='" & cls00Regional.String_Filter(GetDsValue(ds, "vouchernumber", i)) & "'", vpRecordsAffected, vpConnStr)
            cls00Connection.UpdateData("delete from m02payable where vouchernumber='" & cls00Regional.String_Filter(GetDsValue(ds, "vouchernumber", i)) & "'", vpRecordsAffected, vpConnStr)
        Next i
        ds.Clear()

        ds.Clear() : ds.Dispose()
        DsTemp.Clear() : DsTemp.Dispose()
        pMI_Reverse_DeleteSalesAndPayable = True
    End Function
    'finish
    Public Function pUpdateARIN(ByVal vVoucherNumber As String, ByVal vAction As String) As Boolean
        pUpdateARIN = False
        cls00Connection.UpdateData("update m02sales set WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', PostStatus='" & IIf(vAction = "U", "P", "O") & "' where VoucherNumber='" & vVoucherNumber & "'")

        Dim vDsHeader As New DataSet
        vDsHeader = cls00Connection.getDataSet("select * from m02sales where VoucherNumber='" & vVoucherNumber & "'")

        Dim vRsSalesDet As New DataSet
        vRsSalesDet = cls00Connection.getDataSet("SELECT * FROM m02SalesDet WHERE VoucherNumber ='" & vVoucherNumber & "'")

        Dim dblAmount As Double, dblGstAmount As Double, boolVeis As Boolean

        boolVeis = False
        dblAmount = 0
        dblGstAmount = 0

        Dim j As Integer = 0
        For j = 0 To vRsSalesDet.Tables(0).Rows.Count - 1

            If vAction = "U" Then
                If vRsSalesDet.Tables(0).Rows(j)!SubCode.ToString = "STCK" Then
                    Dim strSqlUpdate As String = "UPDATE m02SalesDet SET WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', "

                    If vRsSalesDet.Tables(0).Rows(j)!ManualSlsCost.ToString <> "Y" Then
                        strSqlUpdate = strSqlUpdate &
                            " AvgCost = " & Val(cls14Stock.m14Stock_AvgCost(vRsSalesDet.Tables(0).Rows(j)!RefType.ToString)) & ", " &
                            " CostValue=" & Val(cls14Stock.m14Stock_AvgCost(vRsSalesDet.Tables(0).Rows(j)!RefType.ToString)) & " * " & Val(vRsSalesDet.Tables(0).Rows(j)!Quantity.ToString) & ", " &
                            " EstUnitCost=" & Val(cls14Stock.m14Stock_POSCost(vRsSalesDet.Tables(0).Rows(j)!RefType.ToString)) & ", " &
                            " EstCostValue= " & Val(cls14Stock.m14Stock_POSCost(vRsSalesDet.Tables(0).Rows(j)!RefType.ToString)) & " * " & Val(vRsSalesDet.Tables(0).Rows(j)!Quantity.ToString) & " " &
                            " WHERE Code = " & vRsSalesDet.Tables(0).Rows(j)!code.ToString & " "
                    Else
                        strSqlUpdate = strSqlUpdate &
                            " CostValue=" & Val(vRsSalesDet.Tables(0).Rows(j)!AvgCost.ToString) & " * " & Val(vRsSalesDet.Tables(0).Rows(j)!Quantity.ToString) & ", " &
                            " EstUnitCost=" & Val(cls14Stock.m14Stock_POSCost(vRsSalesDet.Tables(0).Rows(j)!RefType.ToString)) & ", " &
                            " EstCostValue= " & Val(cls14Stock.m14Stock_POSCost(vRsSalesDet.Tables(0).Rows(j)!RefType.ToString)) & " * " & Val(vRsSalesDet.Tables(0).Rows(j)!Quantity.ToString) & " " &
                            " WHERE Code = " & vRsSalesDet.Tables(0).Rows(j)!code.ToString & " "
                    End If

                    If cls00Connection.UpdateData(strSqlUpdate, vpConnStr) = False Then
                        MsgBox("Fail Updating Sales Details Record")
                    End If
                End If
            End If
            Call cls02Sales.Update_ARIN(vDsHeader, vRsSalesDet, vAction, j)
            ' Specialy for VEIS
            If vRsSalesDet.Tables(0).Rows(j)!SubCode.ToString = "VEIS" Then
                boolVeis = True
            Else
                dblAmount = dblAmount + Val(vRsSalesDet.Tables(0).Rows(j)!ValueBase.ToString)
                dblGstAmount = dblGstAmount + Val(vRsSalesDet.Tables(0).Rows(j)!GSTBase.ToString)
            End If
        Next j
        vDsHeader.Clear()
        vDsHeader.Dispose()
        Dim vDsSinv As New DataSet
        vDsSinv = cls00Connection.getDataSet("select * from m02sales where VoucherNumber ='" & vVoucherNumber & "'")

        If vpMod2101 = True Then
            If cls21Hire.isConsolidateInvoiceInvoiceBy = True Then
                Call cls21Hire.m21BillSchedule_Sales_RentalContract_UpdateReverse_ConsolidateByCustomer(vDsSinv, vAction, False)
            Else
                Call cls21Hire.m21BillSchedule_Sales_RentalContract_UpdateReverse(vDsSinv, vAction, False)
            End If
        End If

        vDsSinv.Clear() : vDsSinv.Dispose()

        If dblAmount + dblGstAmount > 0 And boolVeis Then
            ' no finish
            'Call VHP01_HPVIDT01_UPDATE(vRs02Sales!ReferenceOur, "S", vRs02Sales!VoucherNumber, vRs02Sales!Salesdate, vAmount, vGstAmount, "", "ZA", "", "", "U", "ARIN", IIf(IsNull(vRs02Sales!EntryDate), vRs02Sales!Salesdate, vRs02Sales!EntryDate))
        End If
        ' no finish
        'If vpMod0501 = True Then '[ANDREW] 140408 1758 ST0804-35 Check whether ZWheels module on
        '    Call pUpdateZwheelVS() '[ANDREW] 140308 1951 ST0803-33
        'End If

        If vAction = "U" Then Call cls02Sales.Sales_Header_Insert_Commission(vVoucherNumber)
        Call cls02Sales.Sales_RecalculateHeader_Recv_Jrnv(vVoucherNumber)
        Call cls02Sales.Sales_RecalculateHeader_Recv_Jrnv_ExGl(vVoucherNumber)
        Call cls02Sales.Sales_RecalculateHeader_Commission(vVoucherNumber)
        pUpdateARIN = True
    End Function
    'finish
    Public Function pUpdateAP(ByVal vVoucherNumber As String, ByVal vAction As String) As Boolean
        pUpdateAP = False
        cls00Connection.UpdateData("update m02Payable set WebFlowFrom = 'ZS', WebFlowTo = 'ZS', WebEditSource = 'ZS', WebLastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', FlowFrom = 'ZS', FlowTo = 'ZS', EditSource = 'ZS', LastEditDevice = '" & cls00Regional.String_Filter(Strings.Left(SystemInformation.ComputerName, 25)) & "', PostStatus='" & IIf(vAction = "U", "P", "O") & "' where VoucherNumber='" & vVoucherNumber & "'")

        Dim vDsHeader As New DataSet
        vDsHeader = cls00Connection.getDataSet("select * from m02payable where VoucherNumber='" & vVoucherNumber & "'")
        Dim vRsPayableDet As New DataSet
        vRsPayableDet = cls00Connection.getDataSet("SELECT * FROM m02PayableDet WHERE VoucherNumber ='" & vVoucherNumber & "'")


        Dim dblAmount As Double, dblGstAmount As Double, boolVeip As Boolean

        boolVeip = False
        dblAmount = 0
        dblGstAmount = 0

        For j = 0 To RowCount(vRsPayableDet) - 1
            Call cls02Payable.Update_APIN(vDsHeader, vRsPayableDet, vAction, j)
            'Specialy for VEIP
            If vRsPayableDet.Tables(0).Rows(j)!SubCode.ToString = "VEIP" Then
                boolVeip = True
            Else
                dblAmount = dblAmount + Val(vRsPayableDet.Tables(0).Rows(j)!ValueBase.ToString)
                dblGstAmount = dblGstAmount + Val(vRsPayableDet.Tables(0).Rows(j)!GSTBase.ToString)
            End If
        Next j

        If dblAmount + dblGstAmount > 0 And boolVeip Then
            ' no finish
            '    Call VHP01_HPVIDT01_UPDATE(vRs02Payable!ReferenceOur & "", "P", vRs02Payable!VoucherNumber & "", vRs02Payable!Salesdate, vAmount, vGstAmount, "", "ZA", "", "", "U", "APIN", IIf(IsNull(vRs02Payable!EntryDate), vRs02Payable!Salesdate, vRs02Payable!EntryDate))
        End If

        ' no finish
        If vpMod0501 = True Then
            'Call pUpdateZwheelVS() 
        End If

        pUpdateAP = True
    End Function

    Public Sub MISL(ByVal pDsHeader As DataSet, ByVal pDsDetail As DataSet, ByVal I As Integer, ByVal vType As String)
        Dim vDocument_Rev, vDocument_NO As String
        vDocument_Rev = Right(GetDsValue(pDsDetail, "RefType", I), cls00DbSchema.m00FieldsizeZW("HPDOCU01", "DOCU_REV"))
        vDocument_NO = GetDsValue(pDsDetail, "RefType", I).Substring(0, GetDsValue(pDsDetail, "RefType", I).LastIndexOf("-")).Trim
        Try
            Dim Ds As New DataSet, VPV As Double = 0, VRV As Double = 0, VPayable As Double = 0
            Ds = cls00Connection.getDataSet("SELECT SUM(isnull(valuebase,0)) as amt FROM m02payv A ,m02payvdet B  WHERE    A.VOUCHERNUMBER=B.VOUCHERNUMBER    AND A.POSTSTATUS='P'  AND B.SUBCODE='MISL'  AND B.REFTYPE  = '" & GetDsValue(pDsDetail, "RefType", I) & "' AND B.SUBTYPE = '" & GetDsValue(pDsDetail, "SUBTYPE", I) & "' ")
            VPV = Val(GetDsValue(Ds, "amt"))
            Ds = cls00Connection.getDataSet("SELECT SUM(isnull(valuebase,0)) as amt FROM M02RECV A ,M02RECVDET B  WHERE    A.VOUCHERNUMBER=B.VOUCHERNUMBER    AND A.POSTSTATUS='P'  AND B.SUBCODE='MISL'  AND B.REFTYPE  = '" & GetDsValue(pDsDetail, "RefType", I) & "' AND B.SUBTYPE = '" & GetDsValue(pDsDetail, "SUBTYPE", I) & "' ")
            VRV = Val(GetDsValue(Ds, "amt"))
            Ds = cls00Connection.getDataSet("SELECT SUM(isnull(B.valuebase,0)) as amt FROM m02Payable A ,m02PayableDet B  WHERE    A.VOUCHERNUMBER=B.VOUCHERNUMBER    AND A.POSTSTATUS='P'  AND B.SUBCODE='MISL'  AND B.REFTYPE  = '" & GetDsValue(pDsDetail, "RefType", I) & "' AND B.SUBTYPE = '" & GetDsValue(pDsDetail, "SUBTYPE", I) & "' ")
            VPayable = Val(GetDsValue(Ds, "amt"))

            Dim DateStr As String = ""
            Select Case vType
                Case "RECV"
                    DateStr = "RECEIPTDATE"
                Case "APIN"
                    DateStr = "SALESDATE"
                Case Else
                    DateStr = "PAYMENTDATE"
            End Select

            'decision to update slsm 1 or slsm 2, based on subtype
            Dim ReferComm As String = ""
            If GetDsValue(pDsDetail, "SUBTYPE", I) = "SLSM-1" Then
                If GSPostRefererCommFromAccount = True Then
                    ReferComm = "comms_amt= " & (VPV + VPayable - VRV) & ","
                End If
                If vType = "APIN" Then
                    cls00Connection.UpdateData("UPDATE HPDOCU01 Set SlsmPaidAmt = " & (VPV + VPayable - VRV) & ", " & ReferComm & "paiddate=" & cls00Regional.String_SQLDate(GetDsValue(pDsHeader, DateStr)) & " WHERE docu_no = '" & vDocument_NO & "' and docu_rev = '" & vDocument_Rev & "'", vpConnStrZW)
                Else
                    cls00Connection.UpdateData("UPDATE HPDOCU01 Set SlsmPaidAmt = " & (VPV + VPayable - VRV) & ", " & ReferComm & "paiddate=" & cls00Regional.String_SQLDate(GetDsValue(pDsHeader, DateStr)) & " ,ChqNo='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "Cheque")) & "' WHERE docu_no = '" & vDocument_NO & "' and docu_rev = '" & vDocument_Rev & "'", vpConnStrZW)
                End If
            ElseIf GetDsValue(pDsDetail, "SUBTYPE", I) = "SLSM-2" Then
                If GSPostRefererCommFromAccount = True Then
                    ReferComm = "comms2_amt= " & (VPV + VPayable - VRV) & ","
                End If
                If vType = "APIN" Then
                    cls00Connection.UpdateData("UPDATE HPDOCU01 SET SlsmPaidAmt2 = " & (VPV + VPayable - VRV) & ", " & ReferComm & "paiddate2=" & cls00Regional.String_SQLDate(GetDsValue(pDsHeader, DateStr)) & " WHERE docu_no = '" & vDocument_NO & "' and docu_rev = '" & vDocument_Rev & "'", vpConnStrZW)
                Else
                    cls00Connection.UpdateData("UPDATE HPDOCU01 SET SlsmPaidAmt2 = " & (VPV + VPayable - VRV) & ", " & ReferComm & "paiddate2=" & cls00Regional.String_SQLDate(GetDsValue(pDsHeader, DateStr)) & " ,ChqNo2='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "Cheque")) & "' WHERE docu_no = '" & vDocument_NO & "' and docu_rev = '" & vDocument_Rev & "'", vpConnStrZW)
                End If
            End If
            'cls00Connection.UpdateData("UPDATE HPDOCU01 SET SlsmPaidAmt = " & (VPV - VRV) & ", paiddate=" & cls00Regional.String_SQLDate(GetDsValue(pDsHeader, DateStr)) & " ,ChqNo='" & cls00Regional.String_Filter(GetDsValue(pDsHeader, "Cheque")) & "' WHERE docu_no = '" & vDocument_NO & "' and docu_rev = '" & vDocument_Rev & "'", vpConnStrZW)

            Ds.Clear()
            Ds.Dispose()
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub pMIInfo_PostTo_VTInsCom(ByVal vDOCU_NO As String, ByVal vDOCU_REV As String) '[CHENGWENKAI]ST201305-128 0948 28052013
        Dim ds As New DataSet
        ds = cls00Connection.getDataSetZW("SELECT * FROM HPDOCU01 where DOCU_NO='" & cls00Regional.String_Filter(vDOCU_NO) & "' and DOCU_REV='" & cls00Regional.String_Filter(vDOCU_REV) & "' ")
        If RowCount(ds) > 0 Then
            If cls00Connection.UpdateDataZW("UPDATE HPINVT01 SET Polc='" & cls00Regional.String_Filter(GetDsValue(ds, "docu_policy")) & "',incoy='" & cls00Regional.String_Filter(GetDsValue(ds, "ins_incoy")) & _
                                                                "',agent='" & cls00Regional.String_Filter(GetDsValue(ds, "ins_agentd")) & "',sum_ins='" & cls00Regional.String_Filter(GetDsValue(ds, "recvp")) & _
                                                                "',nature='" & cls00Regional.String_Filter(GetDsValue(ds, "ins_NATURE")) & "',comm_dt=" & cls00Regional.String_SQLDate(GetDsValue(ds, "comm_dt")) & _
                                                                ",expire_dt=" & cls00Regional.String_SQLDate(GetDsValue(ds, "expiry_dt")) & ",insur_prem=" & Val(GetDsValue(ds, "tsip")) & _
                                                                ",InsCommRatePct=" & Val(GetDsValue(ds, "commh_pct")) & ",InCoyCommExclBroker=" & Val(GetDsValue(ds, "commh_amt")) & " WHERE REG_NO='" & cls00Regional.String_Filter(GetDsValue(ds, "ins_reg_no")) & "' AND REV='" & cls00Regional.String_Filter(GetDsValue(ds, "ins_reg_rev")) & "' ") = False Then
                MsgBox("Update Error ! ")
            End If
            ds.Clear()
            ds.Dispose()
        End If
    End Sub

    Public Sub pCheckCurrentMI(ByVal code As String)
        Try
            'FLOT
            Dim DicPara As New Dictionary(Of String, Object)
            DicPara.Add("VarChar#@agent", code)

            cls00SPF.ExecuteProcCount("SP_FlinCheckMICurrent", DicPara, vpConnStrZW)
            DicPara.Clear() : DicPara = Nothing

            cls00Connection.UpdateDataZW("update " & vpSqlDatabaseZW88 & ".dbo.hpdssb88 Set MICREDITCURRENT=(select sum(isnull(recvp,0)-isnull(PremPeriodRecv,0)) from HPDOCU01 where isnull(recvp, 0)-isnull(PremPeriodRecv, 0) <> 0 and ins_agents = '" & cls00Regional.String_Filter(code) & "') Where Code = '" & cls00Regional.String_Filter(code) & "'")

        Catch ex As Exception

        End Try
    End Sub

    Public Function MIEX(ByVal pDsDetail As DataSet, ByVal I As Integer) As Boolean
        MIEX = False
        Try
            Dim strSqlPayv As String = "SELECT SUM(ValueBase) AS TotalAmt FROM m02PayvDet WHERE SubCode = 'MIEX' AND RefType = '" & GetDsValue(pDsDetail, "RefType", I) & "' " _
                & " AND VoucherNumber IN (SELECT VoucherNumber FROM m02Payv WHERE PostStatus = 'P')"
            Dim dsPayv As DataSet = cls00Connection.getDataSet(strSqlPayv)

            If RowCount(dsPayv) > 0 Then
                Dim totalAmt As Decimal = Format2Value(GetDsValue(dsPayv, "TotalAmt"))

                Dim vDocument_Rev, vDocument_NO As String
                vDocument_Rev = Right(GetDsValue(pDsDetail, "RefType", I), cls00DbSchema.m00FieldsizeZW("HPDOCU01", "Docu_Rev"))
                vDocument_NO = Left(GetDsValue(pDsDetail, "RefType", I), cls00DbSchema.m00FieldsizeZW("HPDOCU01", "Docu_No"))

                Dim strSqlMI As String = "UPDATE HPDOCU01 SET AddnExp = '" & totalAmt & "', NettP = COMMH_AMT - COMMS_AMT - COMMS2_AMT - COMMD_AMT - COMMA_AMT + OTHER_AMT - " & totalAmt & " " _
                    & " WHERE DOCU_NO = '" & cls00Regional.String_Filter(vDocument_NO) & "' AND DOCU_REV = '" & cls00Regional.String_Filter(vDocument_Rev) & "'"

                cls00Connection.UpdateDataZW(strSqlMI)

                MIEX = True
            End If
        Catch ex As Exception
            Throw ex
        End Try
    End Function

End Class
