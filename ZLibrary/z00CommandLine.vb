Option Explicit On

Public Class z00CommandLine
    Dim vCommandLine As String
    Dim vKeyfile As String, vCallProgram As String, vModule As String, vStaffId As String, vStaffName As String, _
        vGroupAuthority As String, vDepartment As String, vLoginYN As String, vRefType As String, vTabletName As String
    Dim vEntityNo As String

    Private Function CommandLineProcess(ByVal pStrCommandLine As String, Optional ByVal pNumArg As Integer = 0)
        Dim regex As System.Text.RegularExpressions.Regex = New System.Text.RegularExpressions.Regex("(((\[[^\[]*\])|[^[,])*)(,|$)")
        Dim mc As System.Text.RegularExpressions.MatchCollection = regex.Matches(pStrCommandLine)

        Dim lsComm As New List(Of String)()

        For Each m As System.Text.RegularExpressions.Match In mc
            Dim strComm As String = m.ToString()
            If strComm.EndsWith(",") Then strComm = Strings.Left(strComm, strComm.Length - 1)
            strComm = strComm.Replace("[", "").Replace("]", "")
            lsComm.Add(strComm)
        Next

        If pNumArg = 0 Then
            pNumArg = 11
        End If

        Dim BalStr As Decimal = pNumArg - lsComm.Count - 1
        For i = 0 To BalStr
            lsComm.Add("")
        Next

        CommandLineProcess = lsComm.ToArray()
    End Function

    Private Function AppendArray(Of T)(ByVal thisArray() As T, ByVal itemToAppend As T, Optional ByVal IsAppend As Boolean = True) As T()

        If thisArray Is Nothing Then thisArray = New T() {}
        Dim tempList As List(Of T) = thisArray.ToList
        If IsAppend = True Then
            tempList.Add(itemToAppend)
        Else
            tempList.Remove(itemToAppend)
        End If

        Return tempList.ToArray

    End Function

    Public Sub ReadCommandLine()
        Dim strCommandLine As String, strArrCmdLine() As String
        Dim strKeyfile As String, strCallProgram As String, strModule As String, strStaffId As String, strStaffName As String,
            strGroupAuthority As String, strDepartment As String, strLoginYN As String, strRefType As String, strTabletName As String
        Dim strEntityNo As String

        strCommandLine = Command()

        strArrCmdLine = CommandLineProcess(strCommandLine, 12) '[jiancheng] 20130523 ST201305-053
        strKeyfile = Trim(strArrCmdLine(0)) ' Server Name
        strCallProgram = Trim(strArrCmdLine(1)) ' Default 999 - Currently not in use
        strModule = Trim(strArrCmdLine(2)) ' Screen to be called
        strStaffId = Trim(strArrCmdLine(3)) ' Login Staff Id
        strStaffName = Trim(strArrCmdLine(4)) ' Login Staff Name
        strGroupAuthority = Trim(strArrCmdLine(5)) ' Define the Group Authority manually
        strDepartment = Trim(strArrCmdLine(6)) ' Database number - when Login will based on this no. to get the Database Name
        strLoginYN = Trim(strArrCmdLine(7)) ' LoginYN - Define whether the screen to be loaded need to prompt for login security. If no need to login leave it blank, else put "L"
        strRefType = Trim(strArrCmdLine(8)) ' RefType - RefType
        strTabletName = Trim(strArrCmdLine(9))  ' is Ipad [jiancheng] 20130523 ST201305-053
        strEntityNo = Trim(strArrCmdLine(10))
        vpScreenTypeBK = Trim(strArrCmdLine(11))
        cls00Common.SetScreenType(vpScreenTypeBK)

        'Call setCommandLine(strCommandLine, strKeyfile, strCallProgram, strModule, strStaffId, strStaffName, strGroupAuthority, strDepartment, strLoginYN, strRefType)
        If strEntityNo.Length = 0 Then
            Call setCommandLine(strCommandLine, strKeyfile, strCallProgram, strModule, strStaffId, strStaffName, strGroupAuthority, strDepartment, strLoginYN, strRefType, strTabletName)
        Else
            Call setCommandLine(strCommandLine, strKeyfile, strCallProgram, strModule, strStaffId, strStaffName, strGroupAuthority, strDepartment, strLoginYN, strRefType, strTabletName, strEntityNo)
        End If
        Call pReadPWD() '[CHENGWENKAI]ST201304-162 1049 02052013
    End Sub

    Public Sub ReadCommandLine(ByVal pStrCmdLine As String)
        Dim strArrCmdLine() As String
        Dim strKeyfile As String, strCallProgram As String, strModule As String, strStaffId As String, strStaffName As String, _
            strGroupAuthority As String, strDepartment As String, strLoginYN As String, strRefType As String, strTabletName As String

        strArrCmdLine = CommandLineProcess(pStrCmdLine, 10)
        strKeyfile = Trim(strArrCmdLine(1)) ' Server Name
        strCallProgram = Trim(strArrCmdLine(2)) ' Default 999 - Currently not what is the usage of this value
        strModule = Trim(strArrCmdLine(3)) ' Screen to be called
        strStaffId = Trim(strArrCmdLine(4)) ' Login Staff Id
        strStaffName = Trim(strArrCmdLine(5)) ' Login Staff Name
        strGroupAuthority = Trim(strArrCmdLine(6)) ' Define the Group Authority manually
        strDepartment = Trim(strArrCmdLine(7)) ' Database number - when Login will based on this no. to get the Database Name
        strLoginYN = Trim(strArrCmdLine(8)) ' LoginYN - Define whether the screen to be loaded need to prompt for login security. If no need to login leave it blank, else put "L"
        strRefType = Trim(strArrCmdLine(9)) ' RefType - RefType
        strTabletName = Trim(strArrCmdLine(10))  ' is Ipad

        Call setCommandLine(pStrCmdLine, strKeyfile, strCallProgram, strModule, strStaffId, strStaffName, strGroupAuthority, strDepartment, strLoginYN, strRefType)
        Call pReadPWD() '[CHENGWENKAI]ST201304-162 1049 02052013
    End Sub

    Public Sub setCommandLine(ByVal pStrCommandLine As String)
        vCommandLine = pStrCommandLine
    End Sub

    Public Sub setCommandLine(ByVal pCommandLine As String, ByVal pKeyfile As String, ByVal pCallProgram As String, _
                              ByVal pModule As String, ByVal pStaffId As String, ByVal pStaffName As String, _
                              ByVal pGroupAuthority As String, ByVal pDepartment As String, ByVal pLoginYN As String, ByVal pRefType As String)
        setKeyfile(pKeyfile)
        setCallProgram(pCallProgram)
        setModule(pModule)
        setStaffId(pStaffId)
        setStaffName(pStaffName)
        setGroupAuthority(pGroupAuthority)
        setDepartment(pDepartment)
        setLoginYN(pLoginYN)
        SetRefType(pRefType)
    End Sub

    Public Sub setCommandLine(ByVal pCommandLine As String, ByVal pKeyfile As String, ByVal pCallProgram As String, _
                              ByVal pModule As String, ByVal pStaffId As String, ByVal pStaffName As String, _
                              ByVal pGroupAuthority As String, ByVal pDepartment As String, ByVal pLoginYN As String, ByVal pRefType As String, ByVal pTabletName As String)
        setKeyfile(pKeyfile)
        setCallProgram(pCallProgram)
        setModule(pModule)
        setStaffId(pStaffId)
        setStaffName(pStaffName)
        setGroupAuthority(pGroupAuthority)
        setDepartment(pDepartment)
        setLoginYN(pLoginYN)
        SetRefType(pRefType)
        SetTabletName(pTabletName)
    End Sub

    Public Sub setCommandLine(ByVal pCommandLine As String, ByVal pKeyfile As String, ByVal pCallProgram As String, _
                          ByVal pModule As String, ByVal pStaffId As String, ByVal pStaffName As String, _
                          ByVal pGroupAuthority As String, ByVal pDepartment As String, ByVal pLoginYN As String, ByVal pRefType As String, ByVal pTabletName As String, ByVal pEntityNo As String)
        Call setCommandLine(pCommandLine, pKeyfile, pCallProgram, pModule, pStaffId, pStaffName, pGroupAuthority, pDepartment, pLoginYN, pRefType, pTabletName)
        SetEntityNo(pEntityNo)
    End Sub

    Public Sub pReadPWD() '[CHENGWENKAI]ST201304-162 1049 02052013

        Dim path As String = Windows.Forms.Application.StartupPath()
        If Not path.EndsWith("\") Then path = path & "\"

        If System.IO.File.Exists(path & "ZSOFTMAIN.CONFIG") = False Then
            vpDBUserid = "sa"
            vpDBPassword = ""
        Else
            Dim Lines As String() = System.IO.File.ReadAllLines(path & "ZSOFTMAIN.CONFIG")
            For Each LN In Lines
                If Split(LN, "=")(0).ToUpper = "[DBUSERID]" Then
                    vpDBUserid = Split(LN, "=")(1)
                End If
                If Split(LN, "=")(0).ToUpper = "[DBPASSWORD]" Then
                    vpDBPassword = Split(LN, "=")(1)
                End If
            Next
        End If
    End Sub

    Public Function getKeyfile() As String
        Return vKeyfile
    End Function
    Public Function getTabletName() As String
        Return vTabletName
    End Function

    Public Sub setKeyfile(ByVal pKeyfile As String)
        vKeyfile = pKeyfile
    End Sub

    Public Function getCallProgram() As String
        Return vCallProgram
    End Function

    Public Sub setCallProgram(ByVal pCallProgram As String)
        vCallProgram = pCallProgram
    End Sub

    Public Function getModule() As String
        Return vModule
    End Function

    Public Sub setModule(ByVal pModule As String)
        vModule = pModule
    End Sub

    Public Function getStaffId() As String
        Return vStaffId
    End Function

    Public Sub setStaffId(ByVal pStaffId As String)
        vStaffId = pStaffId
    End Sub

    Public Function getStaffName() As String
        Return vStaffName
    End Function

    Public Sub setStaffName(ByVal pStaffName As String)
        vStaffName = Replace(Replace(pStaffName, "[", ""), "]", "")
    End Sub

    Public Function getGroupAuthority() As String
        Return vGroupAuthority
    End Function

    Public Sub setGroupAuthority(ByVal pGroupAuthority As String)
        vGroupAuthority = pGroupAuthority
    End Sub

    Public Function getDepartment() As String
        Return vDepartment
    End Function

    Public Sub setDepartment(ByVal pDepartment As String)
        vDepartment = pDepartment
    End Sub

    Public Function getLoginYN() As String
        Return vLoginYN
    End Function

    Public Sub setLoginYN(ByVal pLoginYN As String)
        vLoginYN = pLoginYN
    End Sub

    Public Function getRefType() As String
        Return vRefType
    End Function

    Public Sub SetRefType(ByVal pRefType As String)
        vRefType = pRefType
    End Sub
    Public Sub SetTabletName(ByVal pTabletName As String)
        vTabletName = pTabletName
    End Sub

    Public Function getEntityNo() As String
        Return vEntityNo
    End Function

    Public Sub setEntityNo(ByVal pEntityNo As String)
        vEntityNo = pEntityNo
    End Sub

    Public Sub pProcessEndByID(ByVal pID As Long)
        If pID = 0 Then Exit Sub
        Try
            Process.GetProcessById(pID).Kill()
        Catch ex As Exception
            'here don't do anything but must catch exception ,because PID not running  then you killed  will error sometimes !
        End Try
    End Sub

End Class
