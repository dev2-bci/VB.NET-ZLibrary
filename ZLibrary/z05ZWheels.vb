Option Explicit On

Imports System.Data.SqlClient

Public Class z05ZWheels

    Public Sub Parameter_Retrieve()
        If vpSqlDatabaseZW = "" Then Exit Sub
        Try
            Dim ds As DataSet = cls00Connection.getDataSet("select CompanyNo from ZSoft where ZWDATABASESUPPORT = '" & cls00Regional.String_Filter(vpSqlDatabaseZW88) & "' AND ISNULL(ZWDATABASEMAIN,'')<>'' ", "Persist Security Info = False;Data Source = " & vpSqlServer & ";Initial Catalog = ZMain;User ID = " & vpDBUserid & ";Password =" & vpDBPassword & ";")
            GScompanyno = New ArrayList
            For D = 0 To RowCount(ds) - 1
                GScompanyno.Add(GetDsValue(ds, "CompanyNo", D))
            Next

            ds.Clear()
            ds.Dispose()

        Catch ex As Exception
            MsgBox("<z05ZWheels.Parameter_Retrieve> " & ex.Message)
        End Try
    End Sub
    ' ************************ Validate IC No.
    Public Function P0ValIc(ByVal LSicno As String) As String
        P0ValIc = ""
        Try
            ' lsicno - checked ic number
            ' return back the reference letter
            Dim X, xx As Integer
            If Len(LSicno) > 9 Then
                P0ValIc = ""
            Else
                X = 1
                xx = 0
                Do While X <= 7
                    xx = Val(Mid(LSicno, X, 1)) * Val(Mid("2765432", X, 1)) + xx
                    X = X + 1
                Loop
                xx = 11 - (xx Mod 11)
                P0ValIc = Mid("ABCDEFGHIZJ", xx, 1)
            End If
        Catch ex As Exception
            MsgBox("<z05ZWheels.P0ValIc> " & ex.Message)
        End Try
    End Function
    '***************************** Validate Vehicle No.
    Public Function P0ValVeh(ByVal LSreg_no As String, _
                         Optional ByVal LSPrompt As String = "") As String

        '[Jackson] ST201401-000083
        'Insert padding function here
        Dim refNum As String = "0123456789"
        Dim valVehID As String = LSreg_no
        Dim ptr As Integer = 1
        Dim valPaddedVehID As String = ""

        Dim countNum As Integer = 0
        Dim ptrStart As Integer = 0

        Dim valVehIDArray = valVehID.ToCharArray()

        Do While ptr < Len(valVehID)
            If IsNumeric(valVehIDArray(ptr)) Then
                countNum += 1
                If ptrStart = 0 Then ptrStart = ptr + 1
            End If
            ptr += 1
        Loop
        'Once received num count and where it begins
        If countNum < 4 And ptrStart > 0 Then
            Dim insertNum As Integer = 4 - countNum 'How many padding to insert
            valPaddedVehID = Mid(valVehID, 1, ptrStart - 1)
            ptr = 0

            Do While ptr < insertNum
                valPaddedVehID = valPaddedVehID & "0"
                ptr += 1
            Loop

            valPaddedVehID = valPaddedVehID & Mid(valVehID, ptrStart)
        End If

        '[Jackson/] ST201401-000083

        Dim ref1, xx As String
        Dim X, x1, x2, x3, xxx As Integer

        'xx = Trim(LSreg_no)
        If valPaddedVehID = "" Then
            xx = Trim(LSreg_no)
        Else
            xx = Trim(valPaddedVehID) '[Jackson/] ST201401-000083
        End If

        ref1 = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
        If Len(xx) > 8 Or Len(xx) < 4 Then 'Exit if length exceeds 8 or less than 4
            P0ValVeh = ""
            If LSPrompt <> "" And LSPrompt = "Y" Then
                MsgBox("The length of vehicle number should between 4 and 8!")
            End If
            Exit Function
        End If
        If InStr(ref1, Right(xx, 1)) = 0 Then 'Check last character if Alphabet if not append to xx with A
            'just to make the last letter to alphabert
            xx = xx & "A"
        End If
        If InStr("0123456789", Mid(xx, 3, 1)) = 0 Then 'Check if 3rd index is number
            xx = Right(xx, Len(xx) - 1) 'xx = Last Character
            x3 = Val(Right(xx, Len(xx) - 2)) 'x3 = 
            X = 2
        End If
        If InStr("0123456789", Mid(xx, 2, 1)) = 0 Then
            x1 = InStr(ref1, Left(xx, 1))
            x2 = InStr(ref1, Mid(xx, 2, 1))
            x3 = Val(Right(xx, Len(xx) - 2))
            X = 2
        Else
            x1 = 0
            x2 = InStr(ref1, Left(xx, 1))
            xx = " " & xx
            x3 = Val(Right(xx, Len(xx) - 2))
            X = 1
        End If
        xxx = 0
        Do While X <= Len(xx) - 1
            xxx = Val(Mid(xx, X, 1)) * Val(Mid("00543200", X, 1)) + xxx
            X = X + 1
        Loop
        X = x1 * 9 + x2 * 4 + xxx
        X = 19 - (X Mod 19)
        P0ValVeh = Mid("BCDEGHJKLMPRSTUXYZA", X, 1)

    End Function
    '***************************** Vehicle No. REV EXIST
    Public Function pVeh_Exist(ByVal vRegNo As String, ByVal vRev As String) As Boolean
        Dim vsql As String
        Dim DS As New DataSet
        vsql = "SELECT * FROM HPVEHI88 WHERE REG_NO = '" & cls00Regional.String_Filter(vRegNo) & "' "
        If vRev <> "" Then
            vsql = vsql & " AND (REV = '" & vRev & "')"
        End If
        DS = cls00Connection.getDataSetZW88(vsql)
        pVeh_Exist = (RowCount(DS) > 0)
        DS.Clear()
        DS.Dispose()
    End Function
    'finish
    Function zDocControl_Add(vPrefix As String) As String
        zDocControl_Add = ""
        Dim vRs10DocControl As New DataSet
        'Dim STR As String = "driver={SQL Server};" _
        '                    & "uid=sa;Password=" & vpSqlPassword & ";server=" _
        '                    & vpSqlServer & ";database=" _
        '                    & "VHP01"
        Dim STR As String = "Persist Security Info=true;" & _
                      "Data Source = " & vpSqlServer & ";" & _
                      "Initial Catalog = " & vpSqlDatabaseZW & ";" & _
                      "User ID = sa;" & _
                      "Password =;"

        vRs10DocControl = cls00Connection.getDataSet("SELECT * FROM m01DocControl WHERE Prefix = '" & vPrefix & "'", STR)
        If RowCount(vRs10DocControl) <= 0 Then
            Dim STRSQL As String = "INSERT INTO m01DocControl (Prefix,GenerateMethod,Period01,Period02,Period03,Period04,Period05,Period06,Period07,Period08,Period09,Period10,Period11,Period12)VALUES(" & _
                "'" & vPrefix & "','Z',1,0,0,0,0,0,0,0,0,0,0,0)"
            cls00Connection.UpdateData(STRSQL, STR)
        End If
        vRs10DocControl.Clear()
        vRs10DocControl = cls00Connection.getDataSet("SELECT * FROM m01DocControl WHERE Prefix = '" & vPrefix & "'", STR)
        cls00Connection.UpdateData("UPDATE m01DocControl SET Period01=Period01+1 WHERE Prefix = '" & GetDsValue(vRs10DocControl, "Prefix") & "'", STR)

        vPrefix = vPrefix & "-" & Format(Val(GetDsValue(vRs10DocControl, "Period01")) + 1, "0000000")
        zDocControl_Add = vPrefix
    End Function
    'finish
    Function zDocControl_Add_ZSOFT(vPrefix As String) As String
        Dim vRs10DocControl As New DataSet
        zDocControl_Add_ZSOFT = ""
        With vRs10DocControl
            vRs10DocControl = cls00Connection.getDataSet("SELECT * FROM m01DocControl WHERE Prefix = '" & vPrefix & "'")
            If RowCount(vRs10DocControl) <= 0 Then
                Dim STRSQL As String = "INSERT INTO m01DocControl (Prefix,GenerateMethod,Period01,Period02,Period03,Period04,Period05,Period06,Period07,Period08,Period09,Period10,Period11,Period12)VALUES(" & _
                    "'" & vPrefix & "','Z',0,0,0,0,0,0,0,0,0,0,0,0)"
                cls00Connection.UpdateData(STRSQL)
            End If
            vRs10DocControl.Clear()
            vRs10DocControl = cls00Connection.getDataSet("SELECT * FROM m01DocControl WHERE Prefix = '" & vPrefix & "'")
            cls00Connection.UpdateData("UPDATE m01DocControl SET Period01=Period01+1 WHERE Prefix ='" & vPrefix & "'")
        End With
        vRs10DocControl = cls00Connection.getDataSet("SELECT * FROM m01DocControl WHERE Prefix = '" & vPrefix & "'")
        vPrefix = vPrefix & Format(Val(GetDsValue(vRs10DocControl, "Period01")), "000000")
        zDocControl_Add_ZSOFT = vPrefix
    End Function
    'finish
    Public Function Roud(ByVal testnum As Double, _
                     ByVal testdec As Integer) As Double
        Dim kamt As Double
        On Error GoTo errHandler

        kamt = 10 ^ testdec
        If testnum > 0 Then
            Roud = Int((testnum + 0.500000001 * (1 / kamt)) * kamt) / kamt
        Else
            Roud = Fix((testnum - 0.499999999 * (1 / kamt)) * kamt) / kamt
        End If
        Exit Function
errHandler:
        Throw New Exception(Err.Number & "  " & Err.Description)
        Roud = testnum
    End Function
    'finish
    ' Only from ZMI to ZHP, so this part is commented
    Public Function P0calLastday(ByVal LDdate1 As Date, _
                             ByVal n As Integer, _
                             ByVal ins_day As Integer, ByVal Adv_pmt As Boolean) As Date
        On Error GoTo errHandler
        Dim dd As Date
        Dim di As Integer

        If Adv_pmt Then n = n - 1
        dd = DateAdd(DateInterval.Month, n, LDdate1)
        ' find out the last day of the month(dd)
        dd = DateAdd(DateInterval.Month, 1, dd)
        dd = DateAdd(DateInterval.Day, -1, CDate(Format(CDate("1" & "/" & Trim(Str(Month(dd))) _
            & "/" & Trim(Str(Year(dd)))), "dd/MM/yyyy")))
        di = dd.Day
        ' -----------------------
        di = IIf(ins_day <= di And ins_day > 0, ins_day, di)


        P0calLastday = CDate(Format(CDate(di & "/" & Month(dd) _
               & "/" & Year(dd)), "dd/MM/yyyy"))

        Exit Function
errHandler:
        MsgBox(Err.Number & "  " & Err.Description, , "Function-P0CalDay")
        P0calLastday = LDdate1
    End Function
    'finish
    Public Function P0calday(ByVal LDdate1 As Date, _
                         ByVal n As Integer, _
                         ByVal ins_day As Integer) As Date
        On Error GoTo errHandler


        Dim dd As Date
        Dim di As Integer
        dd = DateAdd(DateInterval.Month, n, CDate(LDdate1))
        ' find out the last day of the month(dd)
        dd = DateAdd(DateInterval.Month, 1, dd)
        dd = DateAdd(DateInterval.Day, -1, CDate(Format(CDate("1" & "/" & Str(dd.Month) & "/" & Str(dd.Year)), "dd/MM/yyyy")))
        di = dd.Day
        ' -----------------------
        di = IIf(ins_day <= di And ins_day > 0, ins_day, di)
        P0calday = CDate(Format(CDate(di & "/" & Month(dd) _
               & "/" & Year(dd)), "dd/MM/yyyy"))
        Exit Function
errHandler:
        Throw New Exception(Err.Number & "  " & Err.Description)
        P0calday = LDdate1
    End Function
    'finish
    Public Function pChkSMSPhone(ByVal HandPhone As String) As Boolean
        pChkSMSPhone = False
        Dim str As String
        str = Trim(Replace(HandPhone, " ", ""))
        If Not (Left(str, 1) = "8" Or Left(str, 1) = "9") Then Exit Function
        If Len(str) <> 8 Then Exit Function
        pChkSMSPhone = True
    End Function
    'finish
    Public Function SMSServer_pInsertSMS(ByVal DataBaseName As String, ByVal CompNo As String, ByVal SourceModule As String, _
                                                 ByVal SourceDoc As String, ByVal SendType As String, ByVal SendStatus As String, ByVal DateIn As String, ByVal TimeIn As String, _
                                                 ByVal Message As String, ByVal SendTo As String, ByVal SendBy As String, ByVal SendDate As String, _
                                                 ByVal SendTime As String, Optional ByVal TargetDB_Name As String = "", Optional ByVal TargetDB_CoNo As String = "") As Boolean
        SMSServer_pInsertSMS = False
        On Error GoTo ErrorHandle

        If pChkSMSPhone(SendTo) = False Then
            Exit Function
        End If

        If TargetDB_Name = "" Then TargetDB_Name = vpSqlDatabaseZW
        If TargetDB_CoNo = "" Then TargetDB_CoNo = vppZWheelsCompanyNo
        Dim ConnnectStr As String
        ConnnectStr = "Persist Security Info=true;" _
                        & "User ID=sa;Password=" & vpSqlPassword & ";Data Source=" _
                        & vpSqlServer & ";Initial Catalog=" _
                        & TargetDB_Name
        'Dim Con As New SqlClient.SqlConnection
        'Con.Provider = "SQLOLEDB"
        'Con.ConnectionString = ConnnectStr
        'Con.ConnectionTimeout = 90
        'Con.CursorLocation = adUseClient
        '        If Con.State = 1 Then Con.Close
        'Con.Open()
        Dim SQLSTRING As String
        SQLSTRING = "INSERT INTO m07SMSServer (DataBaseName,CompNo,SourceModule,SourceDoc,Type,SendStatus,DateIn,TimeIn,Message,SendTo,SendBy,SendDate,SendTime,EntryStaff,EntryDate,LastAddEditStaff,LastAddEditDate) VALUES('" & cls00Regional.String_Filter(DataBaseName) & "','" & cls00Regional.String_Filter(CompNo) & "','" & cls00Regional.String_Filter(SourceModule) & "','" & cls00Regional.String_Filter(SourceDoc) & "','" & cls00Regional.String_Filter(SendType) & "','" & cls00Regional.String_Filter(SendStatus) & "',convert(datetime,'" & DateIn & "',103),'" & cls00Regional.String_Filter(TimeIn) & "','" & cls00Regional.String_Filter(Message) & "','" & cls00Regional.String_Filter(SendTo) & "','" & cls00Regional.String_Filter(SendBy) & "',convert(datetime,'" & SendDate & "',103),'" & cls00Regional.String_Filter(SendTime) & "','" & UCase(vpStaffId) & "',convert(datetime,'" & Now & "',103),'" & UCase(vpStaffId) & "',convert(datetime,'" & Now & "',103)) "
        If cls00Connection.UpdateData(SQLSTRING, ConnnectStr) = False Then
            Exit Function
        End If
        SMSServer_pInsertSMS = True

        Exit Function
ErrorHandle:
        SMSServer_pInsertSMS = False
    End Function
    'finish
    Public Function P0rate(ByVal LSfinance, ByVal LSmortgage, ByVal LSact, ByVal LDdue_dt) As Single
        ' ***********************************************
        ' LSfinance as finance code
        ' LSmortgage - mortgate Y/N
        ' LSact - bank Y/N
        ' LDdue_dt - next due date
        ' ***********************************************
        If LSmortgage = "Y" Then
            If LSact = "Y" Then
                P0rate = GNrateMortA
            Else
                P0rate = GNrateMortN
            End If
            Exit Function
        End If

        If LSact = "Y" Then  ' act
            P0rate = GNrateLateA
        Else  ' non-act
            P0rate = GNrateLateN
        End If
        LSfinance = Trim(LSfinance)
        If LSfinance = "" Then
            Exit Function
        End If

        Dim LRbankf As New DataSet
        Dim LSsql As String
        Dim LSfield As String = ""
        Dim LsYear As String = "0000"

        If IsDate(LDdue_dt) = True Then
            LsYear = Year(LDdue_dt)
        End If
        LSsql = "SELECT * FROM hpbankDet88 " _
                & "WHERE FinCode='" & LSfinance & "' and year='" & LsYear & "'"
        LRbankf = cls00Connection.getDataSetZW88(LSsql)  'dbreadonly

        If RowCount(LRbankf) <= 0 Then
            LSsql = "SELECT * FROM hpbankDet88 " _
               & "WHERE FinCode='" & LSfinance & "' and year='0000' "
            LRbankf = cls00Connection.getDataSetZW88(LSsql)  'dbreadonly
        End If

        If RowCount(LRbankf) <= 0 Then
            Exit Function
        End If

        With LRbankf
            If LSact <> "Y" Then  ' bank non-act N or blank
                LSsql = "SELECT * FROM hpbank88 " _
              & "WHERE CODE='" & LSfinance & "' "
                LRbankf = cls00Connection.getDataSetZW88(LSsql)  'dbreadonly
                P0rate = Val(GetDsValue(LRbankf, "nact_rate"))
            Else
                If IsDate(LDdue_dt) = False Then
                    Exit Function
                End If
                'If Year(LDdue_dt) = DateAdd(DateInterval.Year, -1, Now).Year Then ' last year
                '    Select Case Month(LDdue_dt)
                '        Case 1
                '            P0rate = Val(GetDsValue(LRbankf, "a_ratel1"))
                '        Case 2
                '            P0rate = Val(GetDsValue(LRbankf, "a_ratel2"))
                '        Case 3
                '            P0rate = Val(GetDsValue(LRbankf, "a_ratel3"))
                '        Case 4
                '            P0rate = Val(GetDsValue(LRbankf, "a_ratel4"))
                '        Case 5
                '            P0rate = Val(GetDsValue(LRbankf, "a_ratel5"))
                '        Case 6
                '            P0rate = Val(GetDsValue(LRbankf, "a_ratel6"))
                '        Case 7
                '            P0rate = Val(GetDsValue(LRbankf, "a_ratel7"))
                '        Case 8
                '            P0rate = Val(GetDsValue(LRbankf, "a_ratel8"))
                '        Case 9
                '            P0rate = Val(GetDsValue(LRbankf, "a_ratel9"))
                '        Case 10
                '            P0rate = Val(GetDsValue(LRbankf, "a_ratel10"))
                '        Case 11
                '            P0rate = Val(GetDsValue(LRbankf, "a_ratel11"))
                '        Case 12
                '            P0rate = Val(GetDsValue(LRbankf, "a_ratel12"))
                '    End Select
                'Else   ' use current year
                Select Case Month(LDdue_dt)
                    'Case 1
                    '    P0rate = Val(GetDsValue(LRbankf, "a_ratec1"))
                    'Case 2
                    '    P0rate = Val(GetDsValue(LRbankf, "a_ratec2"))
                    'Case 3
                    '    P0rate = Val(GetDsValue(LRbankf, "a_ratec3"))
                    'Case 4
                    '    P0rate = Val(GetDsValue(LRbankf, "a_ratec4"))
                    'Case 5
                    '    P0rate = Val(GetDsValue(LRbankf, "a_ratec5"))
                    'Case 6
                    '    P0rate = Val(GetDsValue(LRbankf, "a_ratec6"))
                    'Case 7
                    '    P0rate = Val(GetDsValue(LRbankf, "a_ratec7"))
                    'Case 8
                    '    P0rate = Val(GetDsValue(LRbankf, "a_ratec8"))
                    'Case 9
                    '    P0rate = Val(GetDsValue(LRbankf, "a_ratec9"))
                    'Case 10
                    '    P0rate = Val(GetDsValue(LRbankf, "a_ratec10"))
                    'Case 11
                    '    P0rate = Val(GetDsValue(LRbankf, "a_ratec11"))
                    'Case 12
                    '    P0rate = Val(GetDsValue(LRbankf, "a_ratec12"))

                    'use new table filed  ST201207-71 1951 13072012
                    Case 1
                        P0rate = Val(GetDsValue(LRbankf, "Rate_Mth1"))
                    Case 2
                        P0rate = Val(GetDsValue(LRbankf, "Rate_Mth2"))
                    Case 3
                        P0rate = Val(GetDsValue(LRbankf, "Rate_Mth3"))
                    Case 4
                        P0rate = Val(GetDsValue(LRbankf, "Rate_Mth4"))
                    Case 5
                        P0rate = Val(GetDsValue(LRbankf, "Rate_Mth5"))
                    Case 6
                        P0rate = Val(GetDsValue(LRbankf, "Rate_Mth6"))
                    Case 7
                        P0rate = Val(GetDsValue(LRbankf, "Rate_Mth7"))
                    Case 8
                        P0rate = Val(GetDsValue(LRbankf, "Rate_Mth8"))
                    Case 9
                        P0rate = Val(GetDsValue(LRbankf, "Rate_Mth9"))
                    Case 10
                        P0rate = Val(GetDsValue(LRbankf, "Rate_Mth10"))
                    Case 11
                        P0rate = Val(GetDsValue(LRbankf, "Rate_Mth11"))
                    Case 12
                        P0rate = Val(GetDsValue(LRbankf, "Rate_Mth12"))
                End Select
                'End If   'LAST YEAR  / CURRENT YEAR
            End If ' NACT/ACT
        End With
        Exit Function
errHandler:
        MsgBox(Err.Number & "  " & Err.Description, , "Function-P0Rate")
        P0rate = 18
    End Function
    'finish
    Sub VHP01_HPVPTS01_UPDATE(vSTOCK_ID As String, ByVal vSubCode As String, vTYPEPR As String, vJournal_No As String, vJOURNAL_DT As String, vAmount As Double,
            vCHQ_NO As String, vCHQ_DT As String, vREMARK As String, vSource As String, vAction As String, vDocType As String, vENTRY_DT As String, vOAmount As Double, vOCurr As String, vCostType As String, ByVal pPayRecvToFrom As String)
        Dim vRsStr As String
        If Not IsDate(vJOURNAL_DT) Then
            MsgBox("Sales Date was wrong date format " & vJOURNAL_DT)
            vJOURNAL_DT = Now.ToString("dd/MM/yyyy")
        End If
        If Not IsDate(vENTRY_DT) Then
            MsgBox("Entry Date was wrong date format " & vENTRY_DT)
            vENTRY_DT = Now.ToString("dd/MM/yyyy")
        End If
        If Not IsDate(vCHQ_DT) Then
            MsgBox("Cheque Date was wrong date format " & vCHQ_DT)
            vCHQ_DT = Now.ToString("dd/MM/yyyy")
        End If
        If vAction = "R" Then
            vRsStr = "DELETE FROM HPVPTS01 " &
                            "WHERE JOURNAL_NO = '" & vJournal_No & "' AND " &
                            "SOURCE = 'ZA'"
        Else
            vRsStr = "INSERT INTO HPVPTS01 " &
                       "(STOCK_ID, " &
                        "TYPEPR, " &
                        "JOURNAL_NO, " &
                        "JOURNAL_DT, " &
                        "AMOUNT, " &
                        "CHQ_NO, " &
                        "CHQ_DT, " &
                        "REMARK, " &
                        "Source, " &
                        "DocType, " &
                        "ENTRY_NO, " &
                        "ENTRY_DT,OAMOUNT,OCURR,CostType,subcode,PayRecvToFrom) VALUES "

            vRsStr = vRsStr & "('" & vSTOCK_ID & "" & "'," &
                              " '" & vTYPEPR & "" & "'," &
                              " '" & vJournal_No & "" & "'," &
                              "CONVERT(smalldatetime, '" & vJOURNAL_DT & "', 103)," &
                              " " & vAmount & "," &
                              " '" & cls00Regional.String_Filter(Left(vCHQ_NO, 20)) & "" & "'," &
                              "CONVERT(smalldatetime, '" & vCHQ_DT & "', 103)," &
                              " '" & cls00Regional.String_Filter(vREMARK) & "'," &
                              " '" & vSource & "" & "'," &
                              " '" & vDocType & "" & "'," &
                              " '" & zDocControl_Add_ZSOFT("ZS" & Format(Now, "yy")) & "'," &
                              "CONVERT(smalldatetime, '" & vENTRY_DT & "', 103)," & vOAmount & ",'" & cls00Regional.String_Filter(vOCurr) & "','" & cls00Regional.String_Filter(vCostType) & "','" & cls00Regional.String_Filter(vSubCode) & "','" & cls00Regional.String_Filter(pPayRecvToFrom) & "')"
        End If
        cls00Connection.UpdateDataZW(vRsStr)
    End Sub
    'finish
    Sub VHP01_HPVIDT01_UPDATE(vSTOCK_ID As String,
            vTYPEPS As String,
            vJournal_No As String,
            vJOURNAL_DT As String,
            vAmount As Double,
            vGstAmt As Double,
            vREMARK As String,
            vSource As String,
            vSubCode As String,
            vCostType As String,
            vAction As String,
            vDocType As String,
            vENTRY_DT As String,
            Optional ByVal vCOEID As String = "",
            Optional ByVal vCustCode As String = "",
            Optional ByVal vCustName As String = "",
            Optional ByVal oAmount As Decimal = 0,
            Optional ByVal oGSTAmt As Decimal = 0)

        Dim vRsStr As String

        If vSTOCK_ID = "" And vCOEID.Trim = "" Then Exit Sub

        If oAmount = 0 Then oAmount = oAmount
        If oGSTAmt = 0 Then oGSTAmt = oGSTAmt

        If Not IsDate(vJOURNAL_DT) Then
            MsgBox("Sales Date was wrong date format " & vJOURNAL_DT)
            vJOURNAL_DT = Now.ToString("dd/MM/yyyy")
        End If
        If Not IsDate(vENTRY_DT) Then
            MsgBox("Entry Date was wrong date format " & vENTRY_DT)
            vENTRY_DT = Now.ToString("dd/MM/yyyy")
        End If
        If vAction = "R" Then
            vRsStr = "DELETE FROM HPVIDT01 " &
                        "WHERE JOURNAL_NO = '" & vJournal_No & "' AND " &
                        "SOURCE = 'ZA'"
        Else
            Dim vSubClass As String = ""
            Dim vRs As New DataSet

            vRsStr = "SELECT SUBCLASS FROM HPCTYP88 WHERE SUBCODE = '" & Trim$(vSubCode) & "' AND TYPE = '" & vCostType & "'"

            vRs = cls00Connection.getDataSetZW88(vRsStr)
            If RowCount(vRs) > 0 Then vSubClass = GetDsValue(vRs, "SUBCLASS")
            Dim dsLength As New DataSet
            dsLength = pGetTableFields("HPVIDT01", vpConnStrZW)
            vCOEID = Strings.Left(cls00Regional.String_Filter(vCOEID), pGetFieldLength(dsLength, "COEID"))
            Dim gst = "NA"
            If vGstAmt <> 0 Then
                gst = "SR"
            End If
            vRsStr = "INSERT INTO HPVIDT01 " &
                           "(STOCKID, " &
                            "TYPEPS, " &
                            "JOURNAL_NO, " &
                            "JOURNAL_DT, " &
                            "AMOUNT, " &
                            "OAMOUNT, " &
                            "GST_Type, " &
                            "GST_AMT, " &
                            "OGST_AMT, " &
                            "REMARK, " &
                            "Source, " &
                            "CostType, " &
                            "SubCode, " &
                            "SubClass, " &
                            "DocType, " &
                            "ENTRY_NO, " &
                            "ENTRY_DT,COEID,Vendor,CustName) VALUES "

            vRsStr = vRsStr & "('" & vSTOCK_ID & "" & "'," &
                                  " '" & vTYPEPS & "" & "'," &
                                  " '" & vJournal_No & "" & "'," &
                                  "CONVERT(smalldatetime, '" & vJOURNAL_DT & "', 103)," &
                                  " " & vAmount & "," &
                                  " " & oAmount & "," &
                                  " '" & gst & "'," &
                                  " " & vGstAmt & "," &
                                  " " & oGSTAmt & "," &
                                  " '" & cls00Regional.String_Filter(Left(vREMARK, 15)) & "'," &
                                  " '" & vSource & "" & "'," &
                                  " '" & cls00Regional.String_Filter(Left(vCostType, 10)) & "'," &
                                  " '" & vSubCode & "" & "'," &
                                  " '" & vSubClass & "" & "'," &
                                  " '" & vDocType & "" & "'," &
                                  " '" & zDocControl_Add_ZSOFT("ZS" & Format(Now.Date, "yy")) & "'," &
                                  "CONVERT(smalldatetime, '" & vENTRY_DT & "', 103),N'" & vCOEID & "', " &
                                  " N'" & vCustCode & "', N'" & vCustName & "' )"
        End If


        If cls00Connection.UpdateDataZW(vRsStr) = False Then
            Throw New Exception("Insert into error !")
        End If

        Call cls05VT.PCalPL(vSTOCK_ID, "", "", "")
    End Sub
    'finish
    Public Sub VHP01_HPVIDT01_Recalculate(ByVal LSstock_id As String)
        Dim LScondition0 As String
        Dim LSconditionSPrice, LSconditionSCoe, LSconditionSParf, LSconditionSInv, LSconditionSTotal As String
        Dim LSconditionPPrice, LSconditionPCoe, LSconditionPParf, LSconditionPInv, LSconditionPTotal As String

        Dim vSqlSPrice, vsqlSCoe, vsqlSParf, vsqlSInv, vsqlSTotal As String
        Dim vSqlPPrice, vsqlPCoe, vsqlPParf, vsqlPInv, vsqlPTotal As String
        Dim vSqlA0, vSqlG0 As String
        LScondition0 = "Where Stock_Id = '" & LSstock_id & "'"


        LSconditionSPrice = "Where StockID = '" & LSstock_id & "' and TypePS = 'S' " & _
                            "and SubClass = 'VEHVALUE'"
        LSconditionSCoe = "Where StockID = '" & LSstock_id & "' and TypePS = 'S' " & _
                            "and SubClass = 'COESALES'"
        LSconditionSParf = "Where StockID = '" & LSstock_id & "' and TypePS = 'S' " & _
                            "and SubClass = 'PARFSALES'"
        LSconditionSInv = "Where StockID = '" & LSstock_id & "' and SubCode = 'VEIS' and TypePS = 'S' "

        LSconditionSTotal = "Where StockID = '" & LSstock_id & "' and TypePS = 'S' "


        LSconditionPPrice = "Where StockID = '" & LSstock_id & "' and TypePS = 'P' " & _
                            "and SubClass = 'VEHCOST'"
        LSconditionPCoe = "Where StockID = '" & LSstock_id & "' and TypePS = 'P' " & _
                            "and SubClass = 'COEPURC'"
        LSconditionPParf = "Where StockID = '" & LSstock_id & "' and TypePS = 'P' " & _
                            "and SubClass = 'PARFPURC'"
        LSconditionPInv = "Where StockID = '" & LSstock_id & "' and SubCode = 'VEIP' and TypePS = 'P' "

        LSconditionPTotal = "Where StockID = '" & LSstock_id & "' and TypePS = 'P' "

        vSqlA0 = "UPDATE HPVIDT01 SET AMOUNT = 0 WHERE StockID = '" & LSstock_id & "' AND Amount Is Null"
        vSqlA0 = "UPDATE HPVIDT01 SET OAMOUNT = Amount WHERE StockID = '" & LSstock_id & "' AND OAmount Is Null"
        vSqlG0 = "UPDATE HPVIDT01 SET GST_AMT = 0 WHERE StockID = '" & LSstock_id & "' AND GST_AMT Is Null"
        vSqlG0 = "UPDATE HPVIDT01 SET OGST_AMT = GST_AMT WHERE StockID = '" & LSstock_id & "' AND OGST_AMT Is Null"

        vSqlSPrice = "UPDATE HPINVT01 SET SELL_PRICE = (SELECT SUM(OAMOUNT) FROM HPVIDT01 " & LSconditionSPrice & ") " & LScondition0
        vsqlSCoe = "UPDATE HPINVT01 SET COE_SELL = (SELECT SUM(OAMOUNT) FROM HPVIDT01 " & LSconditionSCoe & ") " & LScondition0
        vsqlSParf = "UPDATE HPINVT01 SET PARF_SELL = (SELECT SUM(OAMOUNT) FROM HPVIDT01 " & LSconditionSParf & ") " & LScondition0
        vsqlSInv = "UPDATE HPINVT01 SET SELL_INVAMT = (SELECT SUM(OAMOUNT)+SUM(OGST_AMT) FROM HPVIDT01 " & LSconditionSInv & ") " & LScondition0
        vsqlSTotal = "UPDATE HPINVT01 SET SELL_Total = (SELECT SUM(OAMOUNT)+SUM(OGST_AMT) FROM HPVIDT01 " & LSconditionSTotal & ") " & LScondition0

        vSqlPPrice = "UPDATE HPINVT01 SET Pur_PRICE = (SELECT SUM(AMOUNT) FROM HPVIDT01 " & LSconditionPPrice & ") " & LScondition0
        vsqlPCoe = "UPDATE HPINVT01 SET COE_Pur = (SELECT SUM(AMOUNT) FROM HPVIDT01 " & LSconditionPCoe & ") " & LScondition0
        vsqlPParf = "UPDATE HPINVT01 SET PARF_Pur = (SELECT SUM(AMOUNT) FROM HPVIDT01 " & LSconditionPParf & ") " & LScondition0
        vsqlPInv = "UPDATE HPINVT01 SET Buy_InvAmt = (SELECT SUM(AMOUNT)+SUM(GST_AMT) FROM HPVIDT01 " & LSconditionPInv & ") " & LScondition0
        vsqlPTotal = "UPDATE HPINVT01 SET Pur_Total = (SELECT SUM(AMOUNT)+SUM(GST_AMT) FROM HPVIDT01 " & LSconditionPTotal & ") " & LScondition0


        cls00Connection.UpdateDataZW(vSqlA0)
        cls00Connection.UpdateDataZW(vSqlG0)

        cls00Connection.UpdateDataZW(vSqlSPrice)
        cls00Connection.UpdateDataZW(vsqlSCoe)
        cls00Connection.UpdateDataZW(vsqlSParf)
        cls00Connection.UpdateDataZW(vsqlSInv)
        cls00Connection.UpdateDataZW(vsqlSTotal)

        cls00Connection.UpdateDataZW(vSqlPPrice)
        cls00Connection.UpdateDataZW(vsqlPCoe)
        cls00Connection.UpdateDataZW(vsqlPParf)
        cls00Connection.UpdateDataZW(vsqlPInv)
        cls00Connection.UpdateDataZW(vsqlPTotal)
        ' Currently GST_Sell is not recalculated
    End Sub
    'finish
    Public Sub VHP01_HPVPCOS01_Update(vSTOCK_ID As String, vCVALUE As Decimal, vGST_TYPE As String, vGST_AMT As Decimal, vREFER As String, vMode As String, vDocType As String, vAction As String, vSource As String, ByVal vCostType As String, ByVal vDesc As String, ByVal vVendorID As String, ByVal vCheque As String)
        Try


            Dim sqlStr As String
            If vAction = "R" Then
                sqlStr = "delete from HPVPCOS01 where DOCTYPE='" & cls00Regional.String_Filter(vDocType) & "' and refer='" & cls00Regional.String_Filter(vREFER) & "' and SOURCE='" & cls00Regional.String_Filter(vSource) & "'"
            Else

                Dim dsLength As New DataSet
                dsLength = pGetTableFields("HPVPCOS01", vpConnStrZW)
                vSTOCK_ID = Strings.Left(cls00Regional.String_Filter(vSTOCK_ID), pGetFieldLength(dsLength, "STOCK_ID"))
                Dim staffID As String = vpStaffId
                staffID = Strings.Left(cls00Regional.String_Filter(staffID), pGetFieldLength(dsLength, "ENTRYSTAFF"))
                Dim entryDate As String = "convert(datetime,'" & Now & "',103)"
                vREFER = Strings.Left(cls00Regional.String_Filter(vREFER), pGetFieldLength(dsLength, "refer"))
                vGST_TYPE = Strings.Left(cls00Regional.String_Filter(vGST_TYPE), pGetFieldLength(dsLength, "GST_TYPE"))
                vCostType = Strings.Left(cls00Regional.String_Filter(vCostType), pGetFieldLength(dsLength, "COSTTYPE"))
                vDesc = Strings.Left(cls00Regional.String_Filter(vDesc), pGetFieldLength(dsLength, "DESC1"))
                vVendorID = Strings.Left(cls00Regional.String_Filter(vVendorID), pGetFieldLength(dsLength, "VENDOR"))
                vCheque = Strings.Left(cls00Regional.String_Filter(vCheque), pGetFieldLength(dsLength, "CHQ_NO"))
                sqlStr = "insert into HPVPCOS01(STOCK_ID,Cvalue,GST_TYPE,GST_AMT,refer,MODE,DOCTYPE,SOURCE,entry_dt,ref_dt,ENTRYSTAFF,ENTRYDATE,LASTADDEDITSTAFF,LASTADDEDITDATE,COSTTYPE,DESC1,VENDOR,CHQ_NO)"
                sqlStr = sqlStr & "values('" & vSTOCK_ID & "'," & vCVALUE & ",'" & vGST_TYPE & "'," & vGST_AMT & ",'" & vREFER & "','" & vMode & "','" & vDocType & "','" & vSource & "'," & entryDate & "," & entryDate & ",'" & staffID & "'," & entryDate & ",'" & staffID & "'," & entryDate & ",'" & vCostType & "','" & vDesc & "','" & vVendorID & "','" & vCheque & "')"
            End If
            cls00Connection.UpdateDataZW(sqlStr)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    Sub VHP01_HPVCOS01_UPDATE(vSTOCK_ID As String, vCostType As String, vVENDOR As String, vCustName As String, vREFER As String, vREF_DT As Date, _
            vDESC1 As String, vDESC2 As String, vCOMMENTS As String, vCVALUE As Double, vGST_TYPE As String, vGST_AMT As Double, vCHQ_NO As String, vENTRY_DT As Date, _
            vSource As String, vDocType As String, vAction As String, vSourceSQL As String, Optional ByVal pSubCode As String = "")

        Dim vRsStr As String
        Dim vCOST_YN As String

        If vDocType = "PAYV" Or vDocType = "APIN" Then
            If vAction = "R" Then
                vCVALUE = -vCVALUE
                vGST_AMT = -vGST_AMT
            End If
        Else
            If vAction = "U" Then
                vCVALUE = -vCVALUE
                vGST_AMT = -vGST_AMT
            End If
        End If

        'vVENDOR = Left(vVENDOR & "", 4)
        vCostType = Left(vCostType & "", 10)
        'vDESC1 = Left(vDESC1 & "", 40)
        'vDESC2 = Left(vDESC2 & "", 40)
        'vCOMMENTS = Left(vCOMMENTS & "", 4000)
        vGST_TYPE = Left(vGST_TYPE & "", 1)

        vDESC1 = Left(vDESC1, cls00DbSchema.m00FieldsizeZW("HPVCOS01", "DESC1"))
        '[Jackson] ST201405-000028 08052014
        If pSubCode = "VEST" Then
            Dim dsGoGLDesc As DataSet = cls00Connection.getDataSet("SELECT * FROM [" & vpSqlDatabase & "].dbo.m01GoGlDesc WHERE Module = 'PAYV' AND SubCode = 'VEST'")
            If dsGoGLDesc.Tables(0).Rows.Count > 0 Then
                If GetDsValue(dsGoGLDesc, "ZVT_Desc") <> "" Then
                    'vDESC1 = Left(GetDsValue(dsGoGLDesc, "ZVT_Desc"), cls00DbSchema.m00FieldsizeZW("HPVCOS01", "DESC1"))
                    vDESC1 = cls02GL.Get_ZVTDesc(vDocType, pSubCode, vREFER, vSourceSQL)
                End If
            End If
            dsGoGLDesc.Clear()
            dsGoGLDesc.Dispose()
        End If
        '[Jackson/] ST201405-000028 08052014
        vDESC2 = Left(vDESC2, cls00DbSchema.m00FieldsizeZW("HPVCOS01", "DESC2"))
        vCOMMENTS = Left(vCOMMENTS, cls00DbSchema.m00FieldsizeZW("HPVCOS01", "COMMENTS"))

        vCOST_YN = VHP88_HPCTYP88_COST_YN(vCostType)

        If cls07Parameter.Parameter_Retrieve_Single("ZWHEELS-VEST-GSTYN") = "N" Then
            vGST_TYPE = "N"
            vGST_AMT = 0
        End If


        If vAction = "R" Then
            vRsStr = "DELETE FROM HPVCOS01 " & _
                            "WHERE REFER = '" & vREFER & "' AND " & _
                            "SOURCE = 'ZA'"
        Else
            vRsStr = "INSERT INTO HPVCOS01 " & _
                       "(STOCK_ID, " & _
                        "COSTTYPE, " & _
                        "VENDOR, " & _
                        "CustName, " & _
                        "REFER, " & _
                        "REF_DT, " & _
                        "DESC1, " & _
                        "DESC2, " & _
                        "COMMENTS, " & _
                        "CVALUE, " & _
                        "GST_TYPE, " & _
                        "GST_AMT, " & _
                        "CHQ_NO, " & _
                        "COST_YN, " & _
                        "ENTRY_DT, " & _
                        "Source, " & _
                        "DocType, " & _
                        "SourceSQLID, " & _
                        "ENTRY_NO) VALUES "

            vRsStr = vRsStr & "('" & cls00Regional.String_Filter(vSTOCK_ID) & "" & "'," & _
                              " '" & cls00Regional.String_Filter(vCostType) & "" & "'," & _
                              " '" & cls00Regional.String_Filter(vVENDOR) & "" & "'," & _
                              " '" & cls00Regional.String_Filter(vCustName) & "" & "'," & _
                              " '" & cls00Regional.String_Filter(vREFER) & "" & "'," & _
                              " CONVERT(smalldatetime, '" & vREF_DT & "', 103)," & _
                              " '" & cls00Regional.String_Filter(vDESC1) & "" & "'," & _
                              " '" & cls00Regional.String_Filter(vDESC2) & "" & "'," & _
                              " '" & cls00Regional.String_Filter(vCOMMENTS) & "" & "'," & _
                              " " & vCVALUE & "," & _
                              " '" & vGST_TYPE & "" & "'," & _
                              " " & vGST_AMT & "," & _
                              " '" & Left(vCHQ_NO, 20) & "" & "'," & _
                              " '" & vCOST_YN & "" & "'," & _
                              " CONVERT(smalldatetime, '" & vENTRY_DT & "', 103)," & _
                              " '" & vSource & "" & "'," & _
                              " '" & vDocType & "" & "'," & _
                              " " & vSourceSQL & "" & "," & _
                              " '" & zDocControl_Add_ZSOFT("ZS" & Format(Now, "yy")) & "')"
        End If

        cls00Connection.UpdateDataZW(vRsStr)
        Call cls05VT.PCalPL(cls00Regional.String_Filter(vSTOCK_ID), "", "", "")
    End Sub
    'finish
    Function VHP88_HPCTYP88_COST_YN(ByVal vTYPE As String) As String
        VHP88_HPCTYP88_COST_YN = ""
        Dim vRsHPCTYP88 As New DataSet
        vRsHPCTYP88 = cls00Connection.getDataSetZW88("SELECT COST_YN FROM HPCTYP88 WHERE TYPE = '" & cls00Regional.String_Filter(vTYPE) & "'")

        If RowCount(vRsHPCTYP88) <= 0 Then
            VHP88_HPCTYP88_COST_YN = "N"
        Else
            VHP88_HPCTYP88_COST_YN = IIf(GetDsValue(vRsHPCTYP88, "COST_YN") = "Y", "Y", "N")
        End If

    End Function
    'finish
    Function VHP88_HPCTYP88_SUBCLASS(ByVal vTYPE As String) As String
        VHP88_HPCTYP88_SUBCLASS = ""
        Dim vRsHPCTYP88 As New DataSet
        vRsHPCTYP88 = cls00Connection.getDataSetZW88("SELECT SUBCLASS FROM HPCTYP88 WHERE TYPE = '" & cls00Regional.String_Filter(vTYPE) & "'")

        If RowCount(vRsHPCTYP88) <= 0 Then
            VHP88_HPCTYP88_SUBCLASS = ""
        Else
            VHP88_HPCTYP88_SUBCLASS = GetDsValue(vRsHPCTYP88, "SUBCLASS")
        End If
        vRsHPCTYP88.Clear() : vRsHPCTYP88.Dispose()
    End Function
    'finish
    Sub VHP01_HPVCMM01_UPDATE(vSTOCK_ID As String, vSUBCODE As String, vSalesMan As String, vTYPE As String, vCommission As Double, vTTL_Paid As Double, vPAY_DT As Date,
            vCHQ_NO As String, vSource As String, vDocType As String, vJournal_No As String, vAction As String, ByVal vItemSubCode As String, Optional vRemarks As String = "", Optional vRefSQLID As Double = 0, Optional vCode As Decimal = 0)
        Try
            Dim vRsStr As String = ""
            If vAction = "R" Then
                vRsStr = "DELETE FROM HPVCMM01 WHERE JOURNAL_NO = '" & vJournal_No & "' AND SOURCE = 'ZA'"
                cls00Connection.UpdateDataZW(vRsStr)
                vRsStr = "update HPVCMM01 set JOURNAL_NO='',ttl_paid=0, chq_no='' where JOURNAL_NO='" & cls00Regional.String_Filter(vJournal_No) & "' and isnull(SOURCE,'')='' and GenType='Manual'"
                cls00Connection.UpdateDataZW(vRsStr)
            Else
                Dim dsIsExist As New DataSet
                dsIsExist = cls00Connection.getDataSetZW("SELECT * FROM hpvcmm01 WHERE RowId=" & Val(vRefSQLID) & " ")

                If vRefSQLID <> 0 And RowCount(dsIsExist) > 0 Then
                    vRsStr = "UPDATE HPVCMM01 SET TTL_Paid='" & IIf((vDocType = "RECV" Or vDocType = "ARIN"), -vTTL_Paid, vTTL_Paid) & "',PAY_DT=CONVERT(datetime, '" & vPAY_DT & "', 103),CHQ_NO='" & cls00Regional.String_Filter(Left(vCHQ_NO, 10)) & "', " &
                                "Remark=Remark + '" & cls00Regional.String_Filter(vRemarks) & "',SourceSQLID=" & vCode & ",JOURNAL_NO='" & cls00Regional.String_Filter(vJournal_No) & "'  WHERE RowId=" & Val(vRefSQLID) & " "

                Else
                    vRsStr = "INSERT INTO HPVCMM01 " & "(STOCK_ID, " & "SalesMan, " & "TYPE, " & "Commission, " &
                      "TTL_Paid, " & "PAY_DT, " & "CHQ_NO, " & "Source, " &
                     "DocType, " & "JOURNAL_NO, " & "SUBCODE, " & "Remark " & ",SourceSQLID) VALUES "
                    vRsStr = vRsStr & "('" & vSTOCK_ID & "'," & " '" & cls00Regional.String_Filter(vSalesMan) & "'," & " '" & vTYPE & "'," & " " & IIf((vDocType = "RECV" Or vDocType = "ARIN"), -vCommission, vCommission) & "," &
                                  " " & IIf((vDocType = "RECV" Or vDocType = "ARIN"), -vTTL_Paid, vTTL_Paid) & "," & "CONVERT(smalldatetime, '" & vPAY_DT & "', 103)," & " '" & cls00Regional.String_Filter(Left(vCHQ_NO, 10)) & "'," & " '" & vSource & "" & "'," &
                                  " '" & vDocType & "'," & " '" & vJournal_No & "'," & " '" & vSUBCODE & "'," & " '" & cls00Regional.String_Filter(vRemarks) & "'," & vCode & ")"
                End If

                If vRsStr <> "" Then cls00Connection.UpdateDataZW(vRsStr)

            End If
            Call cls05VT.PCalPL(cls00Regional.String_Filter(vSTOCK_ID), vSalesMan, vItemSubCode, vAction)

        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Private Function pGenerateSQLDetVECM(ByVal pTable As String, ByVal pRefType As String) As String
        pGenerateSQLDetVECM = ""
        Try
            pGenerateSQLDetVECM = "(SELECT COUNT(*) AS cnt FROM " & pTable & "Det WHERE ItemCode IN ('FINCOMM', 'FININCT', 'INSCOMM') AND SubCode = 'VECM' AND RefType = '" & cls00Regional.String_Filter(pRefType) & "' " _
                & " AND VoucherNumber IN (SELECT VoucherNumber FROM " & pTable & " WHERE PostStatus = 'P'))"
        Catch ex As Exception
            Throw New Exception("<z05ZWheels.pGenerateSQLDetVECM> " & ex.Message)
        End Try
    End Function

    'finish
    Sub VHP01_HPVECM_COMMISSION(ByVal Stock_id As String, ByVal FullyCalc As String)
        Try
            Dim vSalesCommExclBroker As Double = 0, vIncentiveAmt As Double = 0, vInCoyCommExclBroker As Double = 0
            Dim Dsdet As New DataSet

            Using dsTmp As DataSet = cls00Connection.getDataSet("SELECT SUM(cnt) AS total FROM (" & pGenerateSQLDetVECM("m02Recv", Stock_id) & " UNION ALL " & pGenerateSQLDetVECM("m02Sales", Stock_id) _
                                                                & " UNION ALL " & pGenerateSQLDetVECM("m02Payv", Stock_id) & " UNION ALL " & pGenerateSQLDetVECM("m02Payable", Stock_id) & ") AS A")
                If RowCount(dsTmp) > 0 Then
                    If Format2Value(GetDsValue(dsTmp, "total")) = 0 Then
                        Exit Sub
                    End If
                End If
            End Using

            'Case "FINCOMM"
            'Recv
            Dsdet = cls00Connection.getDataSet("select SUM(ISNULL(B.ValueBase,0)) AS TOTAL from m02recv a LEFT OUTER JOIN m02recvDET B  ON A.VOUCHERNUMBER=B.VOUCHERNUMBER WHERE A.POSTSTATUS='P' and b.itemcode='FINCOMM' and b.subcode='VECM' AND B.REFTYPE='" & cls00Regional.String_Filter(Stock_id) & "'")
            vSalesCommExclBroker = Val(GetDsValue(Dsdet, "TOTAL"))
            'Sales
            Dsdet = cls00Connection.getDataSet("select SUM(ISNULL(B.ValueBase,0)) AS TOTAL from m02Sales a LEFT OUTER JOIN m02SalesDet B  ON A.VOUCHERNUMBER=B.VOUCHERNUMBER WHERE A.POSTSTATUS='P' and b.itemcode='FINCOMM' and b.subcode='VECM' AND B.REFTYPE='" & cls00Regional.String_Filter(Stock_id) & "'")
            vSalesCommExclBroker = vSalesCommExclBroker + Val(GetDsValue(Dsdet, "TOTAL"))

            'minus payv and payable
            'payv
            Dsdet = cls00Connection.getDataSet("select SUM(ISNULL(B.ValueBase,0)) AS TOTAL from m02payv a LEFT OUTER JOIN m02payvDET B  ON A.VOUCHERNUMBER=B.VOUCHERNUMBER WHERE A.POSTSTATUS='P' and b.itemcode='FINCOMM' and b.subcode='VECM' AND B.REFTYPE='" & cls00Regional.String_Filter(Stock_id) & "'")
            vSalesCommExclBroker = vSalesCommExclBroker - Val(GetDsValue(Dsdet, "TOTAL"))
            'Payable
            Dsdet = cls00Connection.getDataSet("select SUM(ISNULL(B.ValueBase,0)) AS TOTAL from m02Payable a LEFT OUTER JOIN m02PayableDet B  ON A.VOUCHERNUMBER=B.VOUCHERNUMBER WHERE A.POSTSTATUS='P' and b.itemcode='FINCOMM' and b.subcode='VECM' AND B.REFTYPE='" & cls00Regional.String_Filter(Stock_id) & "'")
            vSalesCommExclBroker = vSalesCommExclBroker - Val(GetDsValue(Dsdet, "TOTAL"))

            cls00Connection.UpdateDataZW("UPDATE HPINVT01 SET SalesCommExclBroker=" & vSalesCommExclBroker & "   WHERE STOCK_ID='" & cls00Regional.String_Filter(Stock_id) & "'")

            'Case "FININCT"
            'Recv
            Dsdet = cls00Connection.getDataSet("select SUM(ISNULL(B.ValueBase,0)) AS TOTAL from m02recv a LEFT OUTER JOIN m02recvDET B  ON A.VOUCHERNUMBER=B.VOUCHERNUMBER WHERE A.POSTSTATUS='P' and b.itemcode='FININCT' and b.subcode='VECM' AND B.REFTYPE='" & cls00Regional.String_Filter(Stock_id) & "'")
            vIncentiveAmt = Val(GetDsValue(Dsdet, "TOTAL"))
            'Sales
            Dsdet = cls00Connection.getDataSet("select SUM(ISNULL(B.ValueBase,0)) AS TOTAL from m02Sales a LEFT OUTER JOIN m02SalesDet B  ON A.VOUCHERNUMBER=B.VOUCHERNUMBER WHERE A.POSTSTATUS='P' and b.itemcode='FININCT' and b.subcode='VECM' AND B.REFTYPE='" & cls00Regional.String_Filter(Stock_id) & "'")
            vIncentiveAmt = vIncentiveAmt + Val(GetDsValue(Dsdet, "TOTAL"))

            'minus payv and payable
            'payv
            Dsdet = cls00Connection.getDataSet("select SUM(ISNULL(B.ValueBase,0)) AS TOTAL from m02payv a LEFT OUTER JOIN m02payvDET B  ON A.VOUCHERNUMBER=B.VOUCHERNUMBER WHERE A.POSTSTATUS='P' and b.itemcode='FININCT' and b.subcode='VECM' AND B.REFTYPE='" & cls00Regional.String_Filter(Stock_id) & "'")
            vIncentiveAmt = vIncentiveAmt - Val(GetDsValue(Dsdet, "TOTAL"))
            'Payable
            Dsdet = cls00Connection.getDataSet("select SUM(ISNULL(B.ValueBase,0)) AS TOTAL from m02Payable a LEFT OUTER JOIN m02PayableDet B  ON A.VOUCHERNUMBER=B.VOUCHERNUMBER WHERE A.POSTSTATUS='P' and b.itemcode='FININCT' and b.subcode='VECM' AND B.REFTYPE='" & cls00Regional.String_Filter(Stock_id) & "'")
            vIncentiveAmt = vIncentiveAmt - Val(GetDsValue(Dsdet, "TOTAL"))

            cls00Connection.UpdateDataZW("UPDATE HPINVT01 SET IncentiveAmt=" & vIncentiveAmt & "   WHERE STOCK_ID='" & cls00Regional.String_Filter(Stock_id) & "'")

            'Case "INSCOMM"
            'Recv
            Dsdet = cls00Connection.getDataSet("select SUM(ISNULL(B.ValueBase,0)) AS TOTAL from m02recv a LEFT OUTER JOIN m02recvDET B  ON A.VOUCHERNUMBER=B.VOUCHERNUMBER WHERE A.POSTSTATUS='P' and b.itemcode='INSCOMM' and b.subcode='VECM' AND B.REFTYPE='" & cls00Regional.String_Filter(Stock_id) & "'")
            vInCoyCommExclBroker = Val(GetDsValue(Dsdet, "TOTAL"))
            'Sales
            Dsdet = cls00Connection.getDataSet("select SUM(ISNULL(B.ValueBase,0)) AS TOTAL from m02Sales a LEFT OUTER JOIN m02SalesDet B  ON A.VOUCHERNUMBER=B.VOUCHERNUMBER WHERE A.POSTSTATUS='P' and b.itemcode='INSCOMM' and b.subcode='VECM' AND B.REFTYPE='" & cls00Regional.String_Filter(Stock_id) & "'")
            vInCoyCommExclBroker = vInCoyCommExclBroker + Val(GetDsValue(Dsdet, "TOTAL"))

            'minus payv and payable
            'payv
            Dsdet = cls00Connection.getDataSet("select SUM(ISNULL(B.ValueBase,0)) AS TOTAL from m02payv a LEFT OUTER JOIN m02payvDET B  ON A.VOUCHERNUMBER=B.VOUCHERNUMBER WHERE A.POSTSTATUS='P' and b.itemcode='INSCOMM' and b.subcode='VECM' AND B.REFTYPE='" & cls00Regional.String_Filter(Stock_id) & "'")
            vInCoyCommExclBroker = vInCoyCommExclBroker - Val(GetDsValue(Dsdet, "TOTAL"))
            'Payable
            Dsdet = cls00Connection.getDataSet("select SUM(ISNULL(B.ValueBase,0)) AS TOTAL from m02Payable a LEFT OUTER JOIN m02PayableDet B  ON A.VOUCHERNUMBER=B.VOUCHERNUMBER WHERE A.POSTSTATUS='P' and b.itemcode='INSCOMM' and b.subcode='VECM' AND B.REFTYPE='" & cls00Regional.String_Filter(Stock_id) & "'")
            vInCoyCommExclBroker = vInCoyCommExclBroker - Val(GetDsValue(Dsdet, "TOTAL"))

            cls00Connection.UpdateDataZW("UPDATE HPINVT01 SET InCoyCommExclBroker=" & vInCoyCommExclBroker & "   WHERE STOCK_ID='" & cls00Regional.String_Filter(Stock_id) & "'")
            Dsdet.Clear() : Dsdet.Dispose()

            Dim Ds As New DataSet
            Ds = cls00Connection.getDataSetZW("SELECT * FROM HPINVT01 WHERE  STOCK_ID='" & cls00Regional.String_Filter(Stock_id) & "'")
            Dim SalesCommExclBroker As Double = Val(GetDsValue(Ds, "SalesCommExclBroker"))
            Dim SalesAmount As Double = Val(GetDsValue(Ds, "SalesAmount"))
            Dim SalesCommRate As Double = Val(GetDsValue(Ds, "SalesCommRate"))
            Dim SalesComm As Double = Val(GetDsValue(Ds, "SalesComm"))
            Dim SalesCommInclBrokerAmt As Double = Val(GetDsValue(Ds, "SalesCommInclBrokerAmt"))
            Dim SalesCommInclBrokerAmt2 As Double = Val(GetDsValue(Ds, "SalesCommInclBrokerAmt2"))
            Dim SalesCommInclBroker As Boolean = DBNull2False(Ds.Tables(0).Rows(0)!SalesCommInclBroker)
            Dim SalesCommInclBroker2 As Boolean = DBNull2False(Ds.Tables(0).Rows(0)!SalesCommInclBroker2)
            Dim SalesCommInclBrokerPct As Double = Val(GetDsValue(Ds, "SalesCommInclBrokerPct"))
            Dim SalesCommInclBrokerPct2 As Double = Val(GetDsValue(Ds, "SalesCommInclBrokerPct2"))


            Dim InCoyCommInclBroker2 As Boolean = DBNull2False(Ds.Tables(0).Rows(0)!InCoyCommInclBroker2)
            Dim InCoyCommInclBroker As Boolean = DBNull2False(Ds.Tables(0).Rows(0)!InCoyCommInclBroker)
            Dim InCoyCommInclBrokerAmt2 As Double = Val(GetDsValue(Ds, "InCoyCommInclBrokerAmt2"))
            Dim InCoyCommInclBrokerAmt As Double = Val(GetDsValue(Ds, "InCoyCommInclBrokerAmt"))

            Dim IncoyCommExclBroker As Double = Val(GetDsValue(Ds, "IncoyCommExclBroker"))
            Dim InCoyCommInclBrokerPct2 As Double = Val(GetDsValue(Ds, "InCoyCommInclBrokerPct2"))
            Dim InCoyCommInclBrokerPct As Double = Val(GetDsValue(Ds, "InCoyCommInclBrokerPct"))

            Dim incoyComm As Double = Val(GetDsValue(Ds, "incoyComm"))

            Dim Br1_pct As Double = Val(GetDsValue(Ds, "Br1_pct"))
            Dim Br2_pct As Double = Val(GetDsValue(Ds, "Br2_pct"))
            Dim Br1_comm As Double = Val(GetDsValue(Ds, "Br1_comm"))
            Dim Br2_comm As Double = Val(GetDsValue(Ds, "Br2_comm"))
            Dim Gross_pl As Double = Val(GetDsValue(Ds, "Gross_pl"))
            Dim PLshare As Double = Val(GetDsValue(Ds, "Gross_pl")) - Val(GetDsValue(Ds, "GST_pay"))

            Ds.Clear() : Ds.Dispose()

            If FullyCalc = "ALL" Then SalesCommExclBroker = Val(SalesAmount) * Val(SalesCommRate) / 100
            SalesComm = Val(SalesCommExclBroker) - Val(SalesCommInclBrokerAmt)
            If SalesCommInclBroker = True Then
                SalesCommInclBrokerAmt = Val(SalesCommExclBroker) * Val(SalesCommInclBrokerPct) / 100
            End If
            If SalesCommInclBroker2 = True Then
                SalesCommInclBrokerAmt2 = Val(SalesCommExclBroker) * Val(SalesCommInclBrokerPct2) / 100
            End If
            SalesComm = Val(SalesCommExclBroker) - Val(SalesCommInclBrokerAmt) - Val(SalesCommInclBrokerAmt2)

            If InCoyCommInclBroker2 = True Then
                InCoyCommInclBrokerAmt2 = Val(IncoyCommExclBroker) * Val(InCoyCommInclBrokerPct2) / 100
            End If
            If InCoyCommInclBroker = True Then
                InCoyCommInclBrokerAmt = Val(IncoyCommExclBroker) * Val(InCoyCommInclBrokerPct) / 100
            End If
            incoyComm = Val(IncoyCommExclBroker) - Val(InCoyCommInclBrokerAmt2) - Val(InCoyCommInclBrokerAmt)

            If Format2Value(Br1_pct) <> 0 Then
                If Mid(GSspare, 15, 1) = "B" Then
                    Br1_comm = Format2Num(Format2Value(Gross_pl) * Format2Value(Br1_pct) / 100)
                Else
                    Br1_comm = Format2Num(Format2Value(PLshare) * Format2Value(Br1_pct) / 100)
                End If
            End If
            If Format2Value(Br2_pct) <> 0 Then
                If Mid(GSspare, 15, 1) = "B" Then
                    Br2_comm = Format2Num(Format2Value(Gross_pl) * Format2Value(Br2_pct) / 100)
                Else
                    Br2_comm = Format2Num(Format2Value(PLshare) * Format2Value(Br2_pct) / 100)
                End If
            End If

            cls00Connection.UpdateDataZW("UPDATE hpinvt01 set SalesCommExclBroker=" & SalesCommExclBroker & "," &
                                                           "SalesCommInclBrokerAmt=" & SalesCommInclBrokerAmt & ",SalesCommInclBrokerAmt2=" & SalesCommInclBrokerAmt2 & "," &
                                                           "SalesComm=" & SalesComm & ",InCoyCommInclBrokerAmt2=" & InCoyCommInclBrokerAmt2 & ", InCoyCommInclBrokerAmt=" & InCoyCommInclBrokerAmt & "," &
                                                           "incoyComm=" & incoyComm & ", Br1_comm=" & Math.Round(Br1_comm, 2) & ",Br2_comm=" & Math.Round(Br2_comm, 2) & " WHERE STOCK_ID='" & cls00Regional.String_Filter(Stock_id) & "' ")

        Catch ex As Exception
            Throw ex
        End Try
    End Sub



    'finish
    Public Function P0due_lte(ByVal LImth As Integer, _
                          ByVal LDrec_dt As Date, _
                          ByVal LDdate As Date, _
                          ByVal LNfst_ins As Double, _
                          ByVal LNins_amt As Double, _
                          ByVal LNlst_ins As Double, _
                          ByVal LNlte_pct As Single, _
                          ByVal LIins_day As Integer, _
                          ByVal LIno_inspd As Integer, _
                          ByVal LIno_ins As Integer, _
                          Optional ByVal LShp_ac As String = "", _
                          Optional ByRef LNmth As Integer = 0) As Double

        P0due_lte = 0
        LNmth = 0
        If IsDate(LDrec_dt) = False Or IsDate(LDdate) = False Or LDrec_dt = "#12:00:00 AM#" Or LDdate = "#12:00:00 AM#" Then
            Exit Function
        End If
        '********************************************************
        Dim mtmp As Double
        Dim LIdueMth, x2 As Integer
        Dim LNcalAmt As Double
        Dim LDdate2 As Date
        Dim LDdate3 As Date, LImth2 As Integer

        P0due_lte = 0
        'Hold the initial data value for later usage as LDdate will changed in the middle of process
        LDdate3 = LDdate
        LImth2 = LImth

        'Add new calculation format to handle instalment no. = 0
        If GSfmtLte = "M" Then 'Daily rate instalment late charge should not involved
            If LShp_ac <> "" Then
                If LNlte_pct = 0 Or LImth = 0 Then
                    P0due_lte = P0Ins_numb(LImth, LDrec_dt, LDdate, LNlte_pct, _
                                        LIins_day, LIno_inspd, LIno_ins, LShp_ac)
                    Exit Function
                End If
            Else
                If LNlte_pct = 0 Or LImth = 0 Then
                    P0due_lte = 0
                    Exit Function
                End If
            End If
        End If

        ' Do While LImth > 0 And LDrec_dt - LDDate > GIduedays
        ' Check after grace days is in the instalement & settlement
        ' Program ldrec_dt - nxt_insdt > giduedays
        Do While LImth > 0 And LDrec_dt > LDdate
            LNcalAmt = LNins_amt
            If LIno_inspd = 0 Then
                LNcalAmt = LNfst_ins
            Else
                If LIno_inspd = LIno_ins - 1 Then
                    LNcalAmt = LNlst_ins
                End If
            End If
            If GSfmtLte = "D" Then
                mtmp = LNcalAmt * (DateDiff(DateInterval.Day, LDdate, LDrec_dt)) / 365 * (LNlte_pct / 100)
            ElseIf GSfmtLte = "M" Then
                ' this time due how many month
                ' use lddate2=lddate compare to ldrec_dt
                LDdate2 = LDdate
                x2 = 0
                Do While LDdate2 < LDrec_dt
                    x2 = x2 + 1
                    LDdate2 = P0calday(LDdate2, 1, LIins_day)
                Loop

                LIdueMth = x2

                LIdueMth = IIf(LIdueMth > 0, LIdueMth, 0)
                mtmp = LNcalAmt * LIdueMth / 12 * (LNlte_pct / 100)
            End If

            mtmp = Roud(mtmp, GIdecLte)
            P0due_lte = Roud(P0due_lte + mtmp, GIdecLte)
            LDdate = P0calday(LDdate, 1, LIins_day)
            LImth = LImth - 1
            LIno_inspd = LIno_inspd + 1
            LNmth = LNmth + 1
        Loop
        'Late charges calculation should include balance amount
        'If GSfmtLte = "M" Then'[CHENGWENKAI]USE BELOW GSCalcBalIns ST201207-88 1155 18072012
        If GSCalcBalIns = "Y" Then
            Dim LNbal_ins As Double
            LNbal_ins = P0Ins_numb(LImth2, LDrec_dt, LDdate3, LNlte_pct, _
                            LIins_day, LIno_inspd, LIno_ins, LShp_ac)
            P0due_lte = P0due_lte + LNbal_ins
        End If

        '[DESC] Based on setting in Zwheel > GD > Company Setup to check whether to cater for -ve value
        If P0due_lte < 0 Then P0due_lte = 0
        'If GSCalcBalIns = "N" Or GSCalcBalIns = "" Then'[CHENGWENKAI]REMOVE AT ST201207-88 1155 18072012
        '    If P0due_lte < 0 Then P0due_lte = 0
        'End If

        If getLateChgCalcFlag() = True Then
            'ROUND UP TO NEAREST DOLLAR
            P0due_lte = Number_Round_Up(P0due_lte, 0)
        End If
        P0due_lte = Math.Round(P0due_lte, 2)
    End Function
    'finish
    Public Function P0Ins_numb(ByVal LImth As Integer, _
                           ByVal LDrec_dt As Date, _
                           ByVal LDdate As Date, _
                           ByVal LNlte_pct As Single, _
                           ByVal LIins_day As Integer, _
                           ByVal LIno_inspd As Integer, _
                           ByVal LIno_ins As Integer, _
                           ByVal LShp_ac As String) As Double

        P0Ins_numb = 0
        Dim mtmp As Double
        Dim LIdueMth, x2 As Integer
        Dim LDdate2 As Date
        Dim LImth2 As Integer

        Dim vRsTemp As New DataSet
        LImth2 = LImth

        vRsTemp = cls00Connection.getDataSetZW("SELECT * FROM HPMAST01 WHERE HP_AC = '" & cls00Regional.String_Filter(LShp_ac) & "'")

        LDdate = LDdate.AddMonths(-1)

        With vRsTemp
            If RowCount(vRsTemp) > 0 Then
                If GSfmtLte = "D" Then
                    '[/CHENGWENKAI]ST201306-74 1635 13062013
                    'mtmp = Val(GetDsValue(vRsTemp, "bal_ins")) * (DateDiff(DateInterval.Day, LDdate, LDrec_dt)) / 365 * (LNlte_pct / 100)
                    If Val(GetDsValue(vRsTemp, "bal_ins")) < 0 And LDrec_dt <= LDdate Then
                        mtmp = 0
                    Else
                        mtmp = Val(GetDsValue(vRsTemp, "bal_ins")) * (DateDiff(DateInterval.Day, LDdate, LDrec_dt)) / 365 * (LNlte_pct / 100)
                    End If
                    '[CHENGWENKAI/]ST201306-74 1635 13062013


                ElseIf GSfmtLte = "M" Then
                    ' this time due how many month
                    ' use lddate2=lddate compare to ldrec_dt
                    LDdate2 = LDdate
                    x2 = 0
                    Do While LDdate2 < LDrec_dt
                        x2 = x2 + 1
                        LDdate2 = P0calday(LDdate2, 1, LIins_day)
                    Loop

                    LIdueMth = x2

                    LIdueMth = IIf(LIdueMth > 0, LIdueMth, 0)
                    mtmp = Val(GetDsValue(vRsTemp, "bal_ins")) * LIdueMth / 12 * (LNlte_pct / 100)
                End If

                mtmp = Roud(mtmp, GIdecLte)
                P0Ins_numb = Roud(P0Ins_numb + mtmp, GIdecLte)
                LDdate = P0calday(LDdate, 1, GetDsValue(vRsTemp, "ins_day"))
                LImth = LImth - 1
                LIno_inspd = Val(GetDsValue(vRsTemp, "no_inspd")) + 1
            End If
        End With

        If P0Ins_numb < 0 Then P0Ins_numb = 0 '[CHENGWENKAI]USE BELOW GSCalcBalIns ST201207-88 1155 18072012
        'If GSCalcBalIns = "N" Or GSCalcBalIns = "" Or LImth2 = 0 Then
        '   If P0Ins_numb < 0 Then P0Ins_numb = 0 
        'End If

        vRsTemp.Clear() : vRsTemp.Dispose()
    End Function
    'finish
    Function getLateChgCalcFlag() As Boolean
        'DECLARE LOCAL VARIABLES
        Dim lRs07Parameter As New DataSet
        Dim lSqlStr As String

        'SET VARIABLES WITH VALUE
        getLateChgCalcFlag = False 'Default the value
        lSqlStr = "SELECT Value FROM m07Parameter WHERE Name = 'ZHP-LTE-CHG-CALC-1'"

        'GET CONNECTION TO DATABASE USING SQL STATEMENT
        lRs07Parameter = cls00Connection.getDataSetZW(lSqlStr)

        With lRs07Parameter
            'RETURN VALUE TO CALLING FUNCTION
            If RowCount(lRs07Parameter) > 0 Then
                'CHECK VALUE FROM TABLE ACCORDINGLY
                If GetDsValue(lRs07Parameter, "Value") = "Y" Then
                    getLateChgCalcFlag = True
                Else
                    getLateChgCalcFlag = False
                End If
            End If
        End With

    End Function
    'finish
    Public Function Number_Round_Up(ByVal vNumber As Double, vDigits As Integer) As Double
        Dim LNnumber As Double, LBnega As Boolean
        vpMini = 0.49 'Round up to nearest Dollar
        If vNumber >= 0 Then
            LBnega = False
        Else
            LBnega = True
        End If

        LNnumber = Math.Abs(vNumber)
        LNnumber = Math.Round(LNnumber + vpMini, vDigits)

        If LBnega = True Then
            LNnumber = -LNnumber
        End If

        Number_Round_Up = LNnumber
    End Function

    Function VHP88_HPHIRE88_EXIST(vIC_NO As String) As Boolean
        VHP88_HPHIRE88_EXIST = False
        Try
            Dim ds10HireSel As DataSet = Nothing
            ds10HireSel = cls00Connection.getDataSetZW88("SELECT * FROM HPHIRE88 WHERE IC_NO = '" & cls00Regional.String_Filter(vIC_NO) & "' ")

            If RowCount(ds10HireSel) > 0 Then
                VHP88_HPHIRE88_EXIST = True
            End If
        Catch ex As Exception
            MsgBox("<z05ZWheels.VHP88_HPHIRE88_EXIST> " & ex.Message)
        End Try
    End Function
    'finish
    Function VHP88_HPHIRE88_NAME(vIC_NO As String) As String
        VHP88_HPHIRE88_NAME = ""
        Dim vRsHPHIR88 As New DataSet

        vRsHPHIR88 = cls00Connection.getDataSetZW88("SELECT NAME FROM HPHIRE88 WHERE IC_NO = '" & cls00Regional.String_Filter(vIC_NO) & "'")

        If RowCount(vRsHPHIR88) <= 0 Then
            VHP88_HPHIRE88_NAME = ""
        Else
            VHP88_HPHIRE88_NAME = cls00Regional.String_Filter(GetDsValue(vRsHPHIR88, "Name"))
        End If
        vRsHPHIR88.Clear()
        vRsHPHIR88.Dispose()
    End Function
    'finish
    Function Vecm_Exist(vVecm As String) As Boolean
        Vecm_Exist = False
        Dim retval As Object
        Dim obj
        retval = Vecm_Array()
        For Each obj In retval
            If UCase(vVecm) = UCase(Left(obj, 8).Trim) Then
                Vecm_Exist = True
                Exit Function
            End If
        Next
    End Function
    'finish
    Function Vecm_Array() As Object
        Dim x(6) As String
        x(0) = "SALESCOM SALES COMMISSION"
        x(1) = "PURCOM   PURCHASE COMMISSION"
        x(2) = "BRCOMM   BROKER COMMISSION"
        x(3) = "FINCOMM   FINANCE COMMISSION"
        x(4) = "FININCT   FINANCE INCENTIVE"
        x(5) = "INSCOMM   INSURANCE COMMISSION"
        Vecm_Array = x
    End Function
    'finish
    Function VHP88VS_HPCTYP88_TYPE_Exist(vTYPE As String) As Boolean
        VHP88VS_HPCTYP88_TYPE_Exist = False
        Dim vpRs10VestSel As New DataSet
        vpRs10VestSel = cls00Connection.getDataSetZW88("SELECT * FROM HPCTYP88 WHERE TYPE = '" & cls00Regional.String_Filter(vTYPE) & "'")

        If RowCount(vpRs10VestSel) <= 0 Then
            VHP88VS_HPCTYP88_TYPE_Exist = False
        Else
            VHP88VS_HPCTYP88_TYPE_Exist = True
        End If
        vpRs10VestSel.Clear()
        vpRs10VestSel.Dispose()
    End Function
    'finish
    Function VHP88_HPDSSB88_NAME(ByVal vCode As String) As String
        VHP88_HPDSSB88_NAME = False
        Dim ds As New DataSet
        ds = cls00Connection.getDataSetZW88("SELECT NAME FROM HPDSSB88 WHERE Code = '" & cls00Regional.String_Filter(vCode) & "'")
        If RowCount(ds) <= 0 Then
            VHP88_HPDSSB88_NAME = ""
        Else
            VHP88_HPDSSB88_NAME = GetDsValue(ds, "name")
        End If
        ds.Clear()
        ds.Dispose()
    End Function
    Function VHP88_HPDSSB88_INACTIVE(ByVal vCode As String) As Boolean
        VHP88_HPDSSB88_INACTIVE = False
        Dim ds As New DataSet
        ds = cls00Connection.getDataSetZW88("SELECT IsInActive FROM HPDSSB88 WHERE Code = '" & cls00Regional.String_Filter(vCode) & "'")
        If RowCount(ds) <= 0 Then
            VHP88_HPDSSB88_INACTIVE = False
        Else
            VHP88_HPDSSB88_INACTIVE = IIf(GetDsValue(ds, "IsInActive") <> "", GetDsValue(ds, "IsInActive"), False)
        End If
        ds.Clear()
        ds.Dispose()
    End Function
    'finish
    Function VHP88_HPDSSB88_MobileNo(ByVal vCode As String) As String
        VHP88_HPDSSB88_MobileNo = False
        Dim ds As New DataSet
        ds = cls00Connection.getDataSetZW88("SELECT PHONE4 FROM HPDSSB88 WHERE Code = '" & cls00Regional.String_Filter(vCode) & "'")
        If RowCount(ds) <= 0 Then
            VHP88_HPDSSB88_MobileNo = ""
        Else
            VHP88_HPDSSB88_MobileNo = GetDsValue(ds, "PHONE4")
        End If
        ds.Clear()
        ds.Dispose()
    End Function
    'finish
    Function VHP88_HPDSSB88_EXIST(ByVal vCode As String) As String
        VHP88_HPDSSB88_EXIST = False
        Dim ds As New DataSet
        ds = cls00Connection.getDataSetZW88("SELECT Code FROM HPDSSB88 WHERE Code = '" & cls00Regional.String_Filter(vCode) & "'")
        If RowCount(ds) <= 0 Then
            VHP88_HPDSSB88_EXIST = False
        Else
            VHP88_HPDSSB88_EXIST = True
        End If
        ds.Clear()
        ds.Dispose()
    End Function
    'finish
    Function VHP88_HPBANK88_NAME(ByVal vCode As String) As String
        VHP88_HPBANK88_NAME = False
        Dim ds As New DataSet
        ds = cls00Connection.getDataSetZW88("SELECT NAME FROM HPBANK88 WHERE Code = '" & cls00Regional.String_Filter(vCode) & "'")
        If RowCount(ds) <= 0 Then
            VHP88_HPBANK88_NAME = ""
        Else
            VHP88_HPBANK88_NAME = GetDsValue(ds, "name")
        End If
        ds.Clear()
        ds.Dispose()
    End Function
    'finish
    Function VHP88_HPBANK88_Exist(ByVal vCode As String) As Boolean
        VHP88_HPBANK88_Exist = False
        Dim ds As New DataSet
        ds = cls00Connection.getDataSetZW88("SELECT NAME FROM HPBANK88 WHERE Code = '" & cls00Regional.String_Filter(vCode) & "'")
        If RowCount(ds) <= 0 Then
            VHP88_HPBANK88_Exist = False
        Else
            VHP88_HPBANK88_Exist = True
            vpSearchItem1 = GetDsValue(ds, "name")
        End If
        ds.Clear()
        ds.Dispose()
    End Function
    'finish
    Function VHP01_HPINVT01_OPEN_STOCK_ID_Exist(vSTOCK_ID As String, Optional ByRef vReg_Rev As String = "") As Boolean
        VHP01_HPINVT01_OPEN_STOCK_ID_Exist = False
        Dim vpRs10VeslSel As New DataSet
        vpRs10VeslSel = cls00Connection.getDataSetZW("SELECT * FROM HPINVT01 WHERE STOCK_ID = '" & cls00Regional.String_Filter(vSTOCK_ID) & "' AND " & _
            "(STATUS IS NULL OR (STATUS <> 'Y' AND STATUS <> 'V')) AND " & _
            "(FSt IS NULL OR FSt <> 'F') ")

        If RowCount(vpRs10VeslSel) <= 0 Then
            VHP01_HPINVT01_OPEN_STOCK_ID_Exist = False
            vReg_Rev = ""
        Else
            VHP01_HPINVT01_OPEN_STOCK_ID_Exist = True
            vReg_Rev = GetDsValue(vpRs10VeslSel, "Reg_no") & " - " & GetDsValue(vpRs10VeslSel, "Rev") & ""
        End If
        vpRs10VeslSel.Clear()
        vpRs10VeslSel.Dispose()
    End Function
    'finish
    Function VHP01_HPINVT01_STOCK_ID_Exist(vSTOCK_ID As String, Optional ByRef vReg_Rev As String = "") As Boolean
        VHP01_HPINVT01_STOCK_ID_Exist = False
        Dim vpRs10VeslSel As New DataSet
        vpRs10VeslSel = cls00Connection.getDataSetZW("SELECT * FROM HPINVT01 WHERE STOCK_ID = '" & cls00Regional.String_Filter(vSTOCK_ID) & "' AND " & _
            "(STATUS IS NULL OR (STATUS <> 'V')) AND (FSt IS NULL OR FSt <> 'F') ")

        If RowCount(vpRs10VeslSel) <= 0 Then
            VHP01_HPINVT01_STOCK_ID_Exist = False
            vReg_Rev = ""
        Else
            VHP01_HPINVT01_STOCK_ID_Exist = True
            vReg_Rev = GetDsValue(vpRs10VeslSel, "Reg_no") & " - " & GetDsValue(vpRs10VeslSel, "Rev") & ""
        End If
        vpRs10VeslSel.Clear()
        vpRs10VeslSel.Dispose()
    End Function

    'finish
    Function VHP01_HPINVT01_AGRCOST(vSTOCK_ID As String) As Double
        Dim LRtemp As New DataSet, LStemp As String
        LStemp = "SELECT AGRCOST FROM HPINVT01 WHERE STOCK_ID = '" & vSTOCK_ID & "'"
        LRtemp = cls00Connection.getDataSetZW(LStemp)
        If RowCount(LRtemp) <= 0 Then
            VHP01_HPINVT01_AGRCOST = 0
        Else
            VHP01_HPINVT01_AGRCOST = Val(GetDsValue(LRtemp, "AGRCOST"))
        End If
        LRtemp.Clear()
        LRtemp.Dispose()
    End Function
    'finish
    Function VHP01_HPVPTS01_PAID(vSTOCK_ID As String) As Double
        Dim LRtemp As New DataSet, LStemp As String
        LStemp = "SELECT SUM(AMOUNT) AS SAMT FROM HPVPTS01 WHERE TYPEPR = 'P' AND STOCK_ID = '" & vSTOCK_ID & "'"
        LRtemp = cls00Connection.getDataSetZW(LStemp)
        If RowCount(LRtemp) <= 0 Then
            VHP01_HPVPTS01_PAID = 0
        Else
            VHP01_HPVPTS01_PAID = Val(GetDsValue(LRtemp, "SAMT"))
        End If
        LRtemp.Clear()
        LRtemp.Dispose()
    End Function

    'finish
    Function VHP01_HPINVT01_paCOSTVALUE(vSTOCK_ID As String) As Double
        Dim LRtemp As New DataSet, LStemp As String
        LStemp = "SELECT paCOSTVALUE FROM HPINVT01 WHERE STOCK_ID = '" & vSTOCK_ID & "'"
        LRtemp = cls00Connection.getDataSetZW(LStemp)
        If RowCount(LRtemp) <= 0 Then
            VHP01_HPINVT01_paCOSTVALUE = 0
        Else
            VHP01_HPINVT01_paCOSTVALUE = Val(GetDsValue(LRtemp, "paCOSTVALUE"))
        End If
        LRtemp.Clear()
        LRtemp.Dispose()
    End Function


    'finish
    Function VHP01_HPINVT01_paGST(vSTOCK_ID As String) As Double
        Dim LRtemp As New DataSet, LStemp As String
        LStemp = "SELECT paGST FROM HPINVT01 WHERE STOCK_ID = '" & vSTOCK_ID & "'"
        LRtemp = cls00Connection.getDataSetZW(LStemp)
        If RowCount(LRtemp) <= 0 Then
            VHP01_HPINVT01_paGST = 0
        Else
            VHP01_HPINVT01_paGST = Val(GetDsValue(LRtemp, "paGST"))
        End If
        LRtemp.Clear()
        LRtemp.Dispose()
    End Function


    Public Function VHP88_Check_Blacklisted(IDCodeAcc As String, ByRef Bla_Code As String, ByRef bla_TypeDesc As String) As Integer
        '====================================
        'Input  : [IDCodeAcc] = a valid ID from contact(company/person)
        'Process: verify if the ID is in Zwheel and is blacklisted
        'Output : [0]=is blacklisted
        '         [1]=is not blacklisted
        '         [2]=ID Not exist in zwheel
        '         [-1]=error, fail to process
        '====================================
        VHP88_Check_Blacklisted = 1
        Try
            If (IDCodeAcc & "") = "" Or cls05ZWheels.VHP88_HPHIRE88_EXIST(IDCodeAcc & "") = False Then
                VHP88_Check_Blacklisted = 2  'not exist
            Else
                Dim ds10HireSel As DataSet = Nothing
                ds10HireSel = cls00Connection.getDataSetZW88("SELECT * FROM HPHIRE88 WHERE IC_NO = '" & cls00Regional.String_Filter(IDCodeAcc & "") & "' ")

                If RowCount(ds10HireSel) > 0 Then
                    ' Check if contains black list type or set black listed code
                    'ST201207-000164 WANGZHEN 
                    If Trim(GetDsValue(ds10HireSel, "Bla_Type")) <> "" Or Len(GetDsValue(ds10HireSel, "Bla_Code")) <> 0 Then
                        VHP88_Check_Blacklisted = 0 'is blacklisted
                        Bla_Code = IIf(Len(GetDsValue(ds10HireSel, "Bla_Code")) <> 0, GetDsValue(ds10HireSel, "Bla_Code"), "")
                        'If GetDsValue(ds10HireSel, "Bla_Type") = "1" Then
                        '    bla_TypeDesc = "Bankrupt"
                        'ElseIf GetDsValue(ds10HireSel, "Bla_Type") = "2" Then
                        '    bla_TypeDesc = "Trouble Maker"
                        'Else
                        '    bla_TypeDesc = ""
                        'End If
                        bla_TypeDesc = VHP88_GetBlackList_Desc(GetDsValue(ds10HireSel, "Bla_Type"))
                    Else
                        VHP88_Check_Blacklisted = 1 'not blacklisted
                    End If
                Else
                    VHP88_Check_Blacklisted = -1
                End If
            End If
        Catch ex As Exception
            MsgBox("<f02RecvEdit.VHP88_Check_Blacklisted> " & ex.Message)
            VHP88_Check_Blacklisted = -1
        End Try
    End Function

    Public Function VHP88_GetBlackList_Desc(pBlaType As String) As String
        VHP88_GetBlackList_Desc = ""
        If pBlaType = "" Then Exit Function
        Try
            Dim dsBlackList As DataSet = Nothing
            dsBlackList = cls00Connection.getDataSetZW88("SELECT * FROM HPBTYP88 WHERE [TYPE]='" & pBlaType & "' ")

            If RowCount(dsBlackList) > 0 Then
                VHP88_GetBlackList_Desc = GetDsValue(dsBlackList, "DESCRIPTN")
            End If
        Catch ex As Exception
            MsgBox("<f02RecvEdit.VHP88_GetBlackList_Desc> " & ex.Message)
        End Try
    End Function
    'finish
    Public Function VHP88_P0calday(ByVal LDdate1 As Date, _
                         ByVal n As Integer, _
                         ByVal ins_day As Integer) As Date
        VHP88_P0calday = LDdate1
        Dim dd As Date
        Dim di As Integer
        dd = DateAdd(DateInterval.Month, n, LDdate1)
        ' find out the last day of the month(dd)
        dd = DateAdd(DateInterval.Month, 1, dd)
        dd = DateAdd(DateInterval.Day, -1, CDate("1" & "/" & Trim$(Str(Month(dd))) & "/" & Trim$(Str(Year(dd)))))
        di = Day(dd)
        ' -----------------------
        di = IIf(ins_day <= di And ins_day > 0, ins_day, di)
        VHP88_P0calday = CDate(di & "/" & Month(dd) & "/" & Year(dd))
    End Function
    'finish
    Function VHP01_HPDOCU01_EXIST(vDocu_no As String) As Boolean
        Dim vpRs10VeslSel As New DataSet

        vpRs10VeslSel = cls00Connection.getDataSetZW("SELECT * FROM HPDOCU01 WHERE docu_no = '" & cls00Regional.String_Filter(Left(vDocu_no, cls00DbSchema.m00FieldsizeZW("HPDOCU01", "Docu_No"))) & "' AND " &
                "docu_rev = '" & Right(vDocu_no, 2) & "' ")

        If RowCount(vpRs10VeslSel) <= 0 Then
            VHP01_HPDOCU01_EXIST = False
        Else
            VHP01_HPDOCU01_EXIST = True
        End If
        vpRs10VeslSel.Clear()
        vpRs10VeslSel.Dispose()
    End Function
    'finish
    Function VHP01_HPPOLC01_REGNO_REV(vDocu_no As String) As String
        VHP01_HPPOLC01_REGNO_REV = ""
        Dim vpRs10VeslSel As New DataSet
        vpRs10VeslSel = cls00Connection.getDataSetZW("SELECT * FROM HPPOLC01 WHERE docu_no = '" & cls00Regional.String_Filter(Left(vDocu_no, 12)) & "' ")

        If RowCount(vpRs10VeslSel) <= 0 Then
            VHP01_HPPOLC01_REGNO_REV = ""
        Else
            VHP01_HPPOLC01_REGNO_REV = GetDsValue(vpRs10VeslSel, "Reg_no") & " - " & GetDsValue(vpRs10VeslSel, "Rev") & ""
        End If
        vpRs10VeslSel.Clear()
        vpRs10VeslSel.Dispose()
    End Function

    Function Vehicle_COEBal_Calc(ByVal reg_no As String, ByVal rev As String, ByVal Bydate As String) As Double
        Vehicle_COEBal_Calc = 0
        If IsDate(Bydate) = False Then Exit Function
        Dim LRcoebl As New DataSet
        Dim LDoreg_dt As String, LDcoe_dt As String, LNcoe_amt As Double
        Dim LDcoe_renew_dt As String, LNcoe_year As Double
        LRcoebl = cls00Connection.getDataSetZW88("SELECT OREG_DT,COE_AMT,COE_DT,new_used,Coe_Renew_Dt,Coe_Year FROM HPVEHI88 WHERE REG_NO = '" & reg_no & "' AND REV = '" & rev & "'")
        If RowCount(LRcoebl) <= 0 Then
            Vehicle_COEBal_Calc = 0
            Exit Function
        ElseIf GetDsValue(LRcoebl, "New_Used") = "N" Then
            Vehicle_COEBal_Calc = Val(GetDsValue(LRcoebl, "coe_amt"))
            Exit Function
        Else
            LDoreg_dt = GetDsValue(LRcoebl, "oreg_dt")
            LDcoe_dt = GetDsValue(LRcoebl, "coe_dt")
            LNcoe_amt = Val(GetDsValue(LRcoebl, "coe_amt"))
            LDcoe_renew_dt = GetDsValue(LRcoebl, "coe_renew_dt")
            LNcoe_year = Val(GetDsValue(LRcoebl, "coe_year"))

            If IsDate(LDcoe_renew_dt) And LNcoe_year > 0 Then
                'ST201503-000364
                'Vehicle_COEBal_Calc = LNcoe_amt * (1 - _
                '((Year(CDate(Bydate)) - Year(LDcoe_renew_dt)) * 12 + Month(CDate(Bydate)) - Month(LDcoe_renew_dt) + IIf(CDate(Bydate).Day >= CDate(LDcoe_renew_dt).Day, 1, 0)) / (LNcoe_year * 12))
                Dim noOfMonths As Integer = DateDiff(DateInterval.Month, CDate(LDcoe_renew_dt), CDate(Bydate))
                Vehicle_COEBal_Calc = LNcoe_amt * (1 - noOfMonths / (LNcoe_year * 12))

            ElseIf (Not IsDate(LDoreg_dt)) Or (Not IsDate(LDcoe_dt)) Or (Not IsDate(Bydate)) Then
                Vehicle_COEBal_Calc = LNcoe_amt
                Exit Function
            Else
                '[/ANDREW] 20130411 ST201304-000084 Stt commented off give "NaN" error when there is division by 0 problem. Split the formula into few parts for checking
                'Vehicle_COEBal_Calc = LNcoe_amt * (1 - _
                '((Year(CDate(Bydate)) - Year(LDoreg_dt)) * 12 + Month(CDate(Bydate)) - Month(LDoreg_dt) + IIf(CDate(Bydate).Day >= CDate(LDoreg_dt).Day, 1, 0)) / ((Year(LDcoe_dt) - Year(LDoreg_dt)) * 12 + Month(LDcoe_dt) - Month(LDoreg_dt)))
                Dim vPart1 As Integer = 0
                Dim vPart2 As Integer = 0
                If IsDate(LDoreg_dt) Then
                    vPart1 = ((Year(CDate(Bydate)) - Year(LDoreg_dt)) * 12 + Month(CDate(Bydate)) - Month(LDoreg_dt) + IIf(CDate(Bydate).Day >= CDate(LDoreg_dt).Day, 1, 0))

                    If IsDate(LDcoe_dt) Then
                        If GSCOEBalancePlusOne AndAlso CDate(Bydate) >= CDate(GSCOEBalancePlusOneDate) Then
                            vPart2 = (Year(LDcoe_dt) - Year(LDoreg_dt)) * 12 + IIf(Month(LDcoe_dt) < Month(LDoreg_dt), Month(LDcoe_dt) - Month(LDoreg_dt) + 1, Month(LDcoe_dt) - Month(LDoreg_dt))
                        Else
                            vPart2 = ((Year(LDcoe_dt) - Year(LDoreg_dt)) * 12 + Month(LDcoe_dt) - Month(LDoreg_dt))
                        End If
                    End If
                End If

                If vPart2 <> 0 Then
                    Vehicle_COEBal_Calc = LNcoe_amt * (1 - vPart1 / vPart2)
                End If
                '[ANDREW/] 20130411 ST201304-000084
            End If
            Vehicle_COEBal_Calc = Math.Round(Vehicle_COEBal_Calc + 0.001, 2)
        End If
        LRcoebl.Clear()
        LRcoebl.Dispose()
    End Function
    '
    Public Sub VHP01_HPINVT01_RECAL_FLOORINTEREST(ByVal Stock_ID As String)
        Dim flr_int As Decimal = 0
        Dim flr_StartDate As String = "", flr_EndDate As String = ""
        Dim flr_Finco As String = "", flr_Remarks As String = ""
        Dim vSourceFrom As String = ""

        Dim dsExists As DataSet = cls00Connection.getDataSet("select 1 from m02PayvDet where RefType='" & cls00Regional.String_Filter(Stock_ID) & "' And SubCode='VEFL' And VoucherNumber in (select VoucherNumber from m02Payv where PostStatus='P')")
        If RowCount(dsExists) > 0 Then
            Dim ds02PayvDet As DataSet = cls00Connection.getDataSet("select Sum(ValueBase) As Flr_Int, MIN(FlrTransDateFrom) As StartDate, MAX(FlrTransDateTo) As EndDate from m02PayvDet where RefType='" & cls00Regional.String_Filter(Stock_ID) & "' And SubCode='VEFL' And VoucherNumber in (select VoucherNumber from m02Payv where PostStatus='P')")

            If RowCount(ds02PayvDet) > 0 Then
                flr_int = Val(GetDsValue(ds02PayvDet, "Flr_Int"))
                flr_StartDate = GetDsValue(ds02PayvDet, "StartDate")
                flr_EndDate = GetDsValue(ds02PayvDet, "EndDate")
                vSourceFrom = "PAYV"
            End If

            ds02PayvDet.Clear()

            ds02PayvDet = cls00Connection.getDataSet("select Top 1 * from m02PayvDet where RefType='" & cls00Regional.String_Filter(Stock_ID) & "' And SubCode='VEFL' And VoucherNumber in (select VoucherNumber from m02Payv where PostStatus='P') Order By Code Desc")
            If RowCount(ds02PayvDet) > 0 Then
                flr_Finco = GetDsValue(ds02PayvDet, "ItemSubCode")
                flr_Remarks = GetDsValue(ds02PayvDet, "Description")
            End If

            ds02PayvDet.Clear()
            ds02PayvDet.Dispose()
        End If

        dsExists.Clear()
        dsExists = cls00Connection.getDataSet("select 1 from m02RecvDet where RefType='" & cls00Regional.String_Filter(Stock_ID) & "' And SubCode='VEFL' And VoucherNumber in (select VoucherNumber from m02Recv where PostStatus='P')")

        If RowCount(dsExists) > 0 Then

            Dim ds02RecvDet As DataSet = cls00Connection.getDataSet("select Sum(ValueBase)*-1 As Flr_Int, MIN(FlrTransDateFrom) As StartDate, MAX(FlrTransDateTo) As EndDate from m02RecvDet where RefType='" & cls00Regional.String_Filter(Stock_ID) & "' And SubCode='VEFL' And VoucherNumber in (select VoucherNumber from m02Recv where PostStatus='P')")

            If RowCount(ds02RecvDet) > 0 Then
                If flr_int = 0 Then vSourceFrom = "RECV"

                flr_int = flr_int + Val(GetDsValue(ds02RecvDet, "Flr_Int"))
                If IsDate(flr_StartDate) And IsDate(GetDsValue(ds02RecvDet, "StartDate")) Then
                    If CDate(flr_StartDate) > CDate(GetDsValue(ds02RecvDet, "StartDate")) Then
                        flr_StartDate = GetDsValue(ds02RecvDet, "StartDate")
                    End If
                ElseIf Not IsDate(flr_StartDate) Then
                    flr_StartDate = GetDsValue(ds02RecvDet, "StartDate")
                End If
                If IsDate(flr_EndDate) And IsDate(GetDsValue(ds02RecvDet, "EndDate")) Then
                    If CDate(flr_EndDate) < CDate(GetDsValue(ds02RecvDet, "EndDate")) Then
                        flr_EndDate = GetDsValue(ds02RecvDet, "EndDate")
                        vSourceFrom = "RECV"
                    End If
                ElseIf Not IsDate(flr_EndDate) Then
                    flr_EndDate = GetDsValue(ds02RecvDet, "EndDate")
                    vSourceFrom = "RECV"
                End If
            End If

            If vSourceFrom = "RECV" Then
                ds02RecvDet.Clear()

                ds02RecvDet = cls00Connection.getDataSet("select Top 1 * from m02RecvDet where RefType='" & cls00Regional.String_Filter(Stock_ID) & "' And SubCode='VEFL' And VoucherNumber in (select VoucherNumber from m02Recv where PostStatus='P') Order By Code Desc")
                If RowCount(ds02RecvDet) > 0 Then
                    flr_Finco = GetDsValue(ds02RecvDet, "ItemSubCode")
                    flr_Remarks = GetDsValue(ds02RecvDet, "Description")
                End If
            End If

            ds02RecvDet.Clear()
            ds02RecvDet.Dispose()

        End If

        dsExists.Clear()
        dsExists = cls00Connection.getDataSet("select 1 from m02PayableDet where RefType='" & cls00Regional.String_Filter(Stock_ID) & "' And SubCode='VEFL' And VoucherNumber in (select VoucherNumber from m02Payable where PostStatus='P')")

        If RowCount(dsExists) > 0 Then

            Dim ds02PayableDet As DataSet = cls00Connection.getDataSet("select Sum(ValueBase) As Flr_Int, MIN(FlrTransDateFrom) As StartDate, MAX(FlrTransDateTo) As EndDate from m02PayableDet where RefType='" & cls00Regional.String_Filter(Stock_ID) & "' And SubCode='VEFL' And VoucherNumber in (select VoucherNumber from m02Payable where PostStatus='P')")

            If RowCount(ds02PayableDet) > 0 Then
                If flr_int = 0 Then vSourceFrom = "APIN"

                flr_int = flr_int + Val(GetDsValue(ds02PayableDet, "Flr_Int"))
                If IsDate(flr_StartDate) And IsDate(GetDsValue(ds02PayableDet, "StartDate")) Then
                    If CDate(flr_StartDate) > CDate(GetDsValue(ds02PayableDet, "StartDate")) Then
                        flr_StartDate = GetDsValue(ds02PayableDet, "StartDate")
                    End If
                ElseIf Not IsDate(flr_StartDate) Then
                    flr_StartDate = GetDsValue(ds02PayableDet, "StartDate")
                End If
                If IsDate(flr_EndDate) And IsDate(GetDsValue(ds02PayableDet, "EndDate")) Then
                    If CDate(flr_EndDate) < CDate(GetDsValue(ds02PayableDet, "EndDate")) Then
                        flr_EndDate = GetDsValue(ds02PayableDet, "EndDate")
                        vSourceFrom = "APIN"
                    End If
                ElseIf Not IsDate(flr_EndDate) Then
                    flr_EndDate = GetDsValue(ds02PayableDet, "EndDate")
                    vSourceFrom = "APIN"
                End If
            End If

            If vSourceFrom = "APIN" Then
                ds02PayableDet.Clear()

                ds02PayableDet = cls00Connection.getDataSet("select Top 1 * from m02PayableDet where RefType='" & cls00Regional.String_Filter(Stock_ID) & "' And SubCode='VEFL' And VoucherNumber in (select VoucherNumber from m02Payable where PostStatus='P') Order By Code Desc")
                If RowCount(ds02PayableDet) > 0 Then
                    flr_Finco = GetDsValue(ds02PayableDet, "ItemSubCode")
                    flr_Remarks = GetDsValue(ds02PayableDet, "Description")
                End If
            End If

            ds02PayableDet.Clear()
            ds02PayableDet.Dispose()

        End If

        Dim strSql As String = " UPDATE hpinvt01 SET " &
                           " flr_Remarks =@txtflr_Remarks  ," &
                           " flr_Finco =@txtflr_Finco, " &
                           " flr_int=@txtflr_int," &
                           " flr_StartDate =@txtflr_StartDate  ," &
                           " flr_EndDate =@txtflr_EndDate,  " &
                           " FlowFrom = 'ZS', " &
                           " FlowTo = 'ZS', " &
                           " EditSource = 'ZS' " &
                           " WHERE Stock_ID =@Stock_ID "

        Dim conn As New SqlConnection(vpConnStrZW)
        conn.Open()
        ' Create SQL Command
        Dim MyCommand As SqlCommand = conn.CreateCommand()
        MyCommand.CommandText = strSql

        ' Add Parameter
        MyCommand.Parameters.Add(New SqlParameter("@txtflr_Remarks", SqlDbType.NVarChar)).Value = flr_Remarks
        MyCommand.Parameters.Add(New SqlParameter("@txtflr_Finco", SqlDbType.NVarChar)).Value = flr_Finco
        MyCommand.Parameters.Add(New SqlParameter("@txtflr_int", SqlDbType.Decimal)).Value = Val(flr_int)
        If IsDate(flr_StartDate) Then
            MyCommand.Parameters.Add(New SqlParameter("@txtflr_StartDate", SqlDbType.DateTime)).Value = CDate(flr_StartDate)
        Else
            MyCommand.Parameters.Add(New SqlParameter("@txtflr_StartDate", SqlDbType.DateTime)).Value = DBNull.Value
        End If

        If IsDate(flr_EndDate) Then
            MyCommand.Parameters.Add(New SqlParameter("@txtflr_EndDate", SqlDbType.DateTime)).Value = CDate(flr_EndDate)
        Else
            MyCommand.Parameters.Add(New SqlParameter("@txtflr_EndDate", SqlDbType.DateTime)).Value = DBNull.Value
        End If
        MyCommand.Parameters.Add(New SqlParameter("@Stock_ID", SqlDbType.NVarChar)).Value = Stock_ID

        ' Execute SQL Query
        MyCommand.ExecuteNonQuery()

    End Sub

    Public Function pGetLateRatePctByFinance(ByVal pFinance As String, ByVal pdate As Date) As Decimal
        pGetLateRatePctByFinance = 0
        Try
            Using ds As DataSet = cls00Connection.getDataSetZW88("SELECT * FROM HPBANK88 WHERE CODE = '" & cls00Regional.String_Filter(pFinance) & "'")
                If RowCount(ds) > 0 Then
                    Dim tmp As Decimal = Val(GetDsValue(ds, "nact_rate"))
                    If tmp <> 0 Then
                        pGetLateRatePctByFinance = tmp
                    End If
                End If
            End Using

            Using dsDet As DataSet = cls00Connection.getDataSetZW88("SELECT * FROM HPBANKDET88 WHERE FinCode = '" & cls00Regional.String_Filter(pFinance) & "' 
                                                                     AND YEAR IN ('" & pdate.Year & "', '0000') ORDER BY YEAR DESC ")
                If RowCount(dsDet) > 0 Then
                    Select Case Month(pdate)
                        Case 1
                            pGetLateRatePctByFinance = Val(GetDsValue(dsDet, "Rate_Mth1"))
                        Case 2
                            pGetLateRatePctByFinance = Val(GetDsValue(dsDet, "Rate_Mth2"))
                        Case 3
                            pGetLateRatePctByFinance = Val(GetDsValue(dsDet, "Rate_Mth3"))
                        Case 4
                            pGetLateRatePctByFinance = Val(GetDsValue(dsDet, "Rate_Mth4"))
                        Case 5
                            pGetLateRatePctByFinance = Val(GetDsValue(dsDet, "Rate_Mth5"))
                        Case 6
                            pGetLateRatePctByFinance = Val(GetDsValue(dsDet, "Rate_Mth6"))
                        Case 7
                            pGetLateRatePctByFinance = Val(GetDsValue(dsDet, "Rate_Mth7"))
                        Case 8
                            pGetLateRatePctByFinance = Val(GetDsValue(dsDet, "Rate_Mth8"))
                        Case 9
                            pGetLateRatePctByFinance = Val(GetDsValue(dsDet, "Rate_Mth9"))
                        Case 10
                            pGetLateRatePctByFinance = Val(GetDsValue(dsDet, "Rate_Mth10"))
                        Case 11
                            pGetLateRatePctByFinance = Val(GetDsValue(dsDet, "Rate_Mth11"))
                        Case 12
                            pGetLateRatePctByFinance = Val(GetDsValue(dsDet, "Rate_Mth12"))
                    End Select
                End If
            End Using
        Catch ex As Exception
            Throw ex
        End Try
    End Function

End Class
