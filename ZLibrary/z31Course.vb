
#Region "LIBRARIES"

' Standard Libraries
Imports System.Data.SqlClient

' Customize Libraries
Imports ZLibrary
Imports ZLibrary.mGlobal
Imports ZSelection

#End Region

Public Class z31Course
    Public Function m31SubjectID_EXIST(ByVal SubjectID As String) As Boolean
        m31SubjectID_EXIST = False
        Dim ds As New DataSet
        ds = cls00Connection.getDataSet("Select * from m31SubjectMaster where SubjectID = '" & cls00Regional.String_Filter(SubjectID) & "'")
        If RowCount(ds) > 0 Then
            m31SubjectID_EXIST = True
        Else
            m31SubjectID_EXIST = False
        End If
        ds.Clear()
        ds.Dispose()
    End Function

    Public Function m31SubjectCode_EXIST(ByVal SubjectCode As String) As Boolean
        m31SubjectCode_EXIST = False
        Dim ds As New DataSet
        ds = cls00Connection.getDataSet("Select * from m31SubjectMaster where SubjectCode = '" & cls00Regional.String_Filter(SubjectCode) & "'")
        If RowCount(ds) > 0 Then
            m31SubjectCode_EXIST = True
        Else
            m31SubjectCode_EXIST = False
        End If
        ds.Clear()
        ds.Dispose()
    End Function

    Public Function m31CourseSemesterSEQ_EXIST(ByVal SeqID As String, ByVal CourseID As String) As Boolean
        m31CourseSemesterSEQ_EXIST = False
        Dim ds As New DataSet
        ds = cls00Connection.getDataSet("Select * from m31CourseSemester where SeqID = '" & cls00Regional.String_Filter(SeqID) & "' And CourseID = '" & cls00Regional.String_Filter(CourseID) & "'")
        If RowCount(ds) > 0 Then
            m31CourseSemesterSEQ_EXIST = True
        Else
            m31CourseSemesterSEQ_EXIST = False
        End If
        ds.Clear()
        ds.Dispose()
    End Function

    Public Function m31CourseSubjectSEQ_EXIST(ByVal SeqID As String, ByVal CourseID As String) As Boolean
        m31CourseSubjectSEQ_EXIST = False
        Dim ds As New DataSet
        ds = cls00Connection.getDataSet("Select * from m31CourseSubject where SeqID = '" & cls00Regional.String_Filter(SeqID) & "' And CourseID = '" & cls00Regional.String_Filter(CourseID) & "'")
        If RowCount(ds) > 0 Then
            m31CourseSubjectSEQ_EXIST = True
        Else
            m31CourseSubjectSEQ_EXIST = False
        End If
        ds.Clear()
        ds.Dispose()
    End Function

    Public Function m31CourseID_EXIST(ByVal CourseID As String) As Boolean
        m31CourseID_EXIST = False
        Dim ds As New DataSet
        ds = cls00Connection.getDataSet("Select * from m31Course where CourseID = '" & cls00Regional.String_Filter(CourseID) & "'")
        If RowCount(ds) > 0 Then
            m31CourseID_EXIST = True
        Else
            m31CourseID_EXIST = False
        End If
        ds.Clear()
        ds.Dispose()
    End Function

    Public Function m31CourseCode_EXIST(ByVal CourseCode As String) As Boolean
        m31CourseCode_EXIST = False
        Dim ds As New DataSet
        ds = cls00Connection.getDataSet("Select * from m31Course where CourseCode = '" & cls00Regional.String_Filter(CourseCode) & "'")
        If RowCount(ds) > 0 Then
            m31CourseCode_EXIST = True
        Else
            m31CourseCode_EXIST = False
        End If
        ds.Clear()
        ds.Dispose()
    End Function

    Public Function m31ClassCode_EXIST(ByVal ClassCode As String) As Boolean
        m31ClassCode_EXIST = False
        Dim ds As New DataSet
        ds = cls00Connection.getDataSet("Select * from m31ClassArrangement where ClassCode = '" & cls00Regional.String_Filter(ClassCode) & "'")
        If RowCount(ds) > 0 Then
            m31ClassCode_EXIST = True
        Else
            m31ClassCode_EXIST = False
        End If
        ds.Clear()
        ds.Dispose()
    End Function

    Public Function m31StudentID_EXIST(ByVal ClassCode As String) As Boolean
        m31StudentID_EXIST = False
        Dim ds As New DataSet
        ds = cls00Connection.getDataSet("Select * from m31ClassAttendance where StudentID = '" & cls00Regional.String_Filter(ClassCode) & "'")
        If RowCount(ds) > 0 Then
            m31StudentID_EXIST = True
        Else
            m31StudentID_EXIST = False
        End If
        ds.Clear()
        ds.Dispose()
    End Function


    Public Function GetCourseName(ByVal vCouseID As String) As String
        GetCourseName = ""
        Try
            Dim strsql = "Select * from m31Course where CourseID= '" & vCouseID & "'"
            Dim dsTemp As DataSet = cls00Connection.getDataSet(strsql, vpConnStr)

            If RowCount(dsTemp) > 0 Then
                GetCourseName = GetDsValue(dsTemp, "CourseName")
            End If
        Catch ex As Exception
            MsgBox("<Z31Course.GetCourseName> " & ex.Message)
        End Try
    End Function

    Public Function GetCourseFees(ByVal vIntakeID As String) As String
        GetCourseFees = ""
        Try
            Dim strsql = "Select * from m31CourseIntake where IntakeID= '" & vIntakeID & "'"
            Dim dsTemp As DataSet = cls00Connection.getDataSet(strsql, vpConnStr)

            If RowCount(dsTemp) > 0 Then
                GetCourseFees = GetDsValue(dsTemp, "CourseFees")
            End If
        Catch ex As Exception
            MsgBox("<Z31Course.GetCourseFees> " & ex.Message)
        End Try
    End Function

    Public Function GetCourseDescription(ByVal vCouseID As String) As String
        GetCourseDescription = ""
        Try
            Dim strsql = "Select * from m31Course where CourseID= '" & vCouseID & "'"
            Dim dsTemp As DataSet = cls00Connection.getDataSet(strsql, vpConnStr)

            If RowCount(dsTemp) > 0 Then
                GetCourseDescription = GetDsValue(dsTemp, "Description")
            End If
        Catch ex As Exception
            MsgBox("<Z31Course.GetCourseDescription> " & ex.Message)
        End Try
    End Function

    Public Function GetIntakeDescription(ByVal vIntakeID As String) As String
        GetIntakeDescription = ""
        Try
            Dim strsql = "Select * from m31CourseIntake where IntakeID= '" & vIntakeID & "'"
            Dim dsTemp As DataSet = cls00Connection.getDataSet(strsql, vpConnStr)

            If RowCount(dsTemp) > 0 Then
                GetIntakeDescription = GetDsValue(dsTemp, "Description")
            End If
        Catch ex As Exception
            MsgBox("<Z31Course.GetIntakeDescription> " & ex.Message)
        End Try
    End Function

    Public Function GetIntakeProjStartDate(ByVal vIntakeID As String) As String
        GetIntakeProjStartDate = ""
        Try
            Dim strsql = "Select * from m31CourseIntake where IntakeID= '" & vIntakeID & "'"
            Dim dsTemp As DataSet = cls00Connection.getDataSet(strsql, vpConnStr)

            If RowCount(dsTemp) > 0 Then
                GetIntakeProjStartDate = GetDsValue(dsTemp, "ProjectedStartDate")
            End If
        Catch ex As Exception
            MsgBox("<Z31Course.GetIntakeProjStartDate> " & ex.Message)
        End Try
    End Function

    Public Function GetIntakeProjEndDate(ByVal vIntakeID As String) As String
        GetIntakeProjEndDate = ""
        Try
            Dim strsql = "Select * from m31CourseIntake where IntakeID= '" & vIntakeID & "'"
            Dim dsTemp As DataSet = cls00Connection.getDataSet(strsql, vpConnStr)

            If RowCount(dsTemp) > 0 Then
                GetIntakeProjEndDate = GetDsValue(dsTemp, "ProjectedEndDate")
            End If
        Catch ex As Exception
            MsgBox("<Z31Course.GetIntakeProjEndDate> " & ex.Message)
        End Try
    End Function

    Public Function m31IntakeCourseSubjectSEQ_EXIST(ByVal vSeqID As String, ByVal vIntakeID As String) As Boolean
        m31IntakeCourseSubjectSEQ_EXIST = False
        Dim ds As New DataSet
        ds = cls00Connection.getDataSet("Select * from m31IntakeCourseSubject where SeqID = '" & cls00Regional.String_Filter(vSeqID) & "' and IntakeID='" & vIntakeID & "'")
        If RowCount(ds) > 0 Then
            m31IntakeCourseSubjectSEQ_EXIST = True
        Else
            m31IntakeCourseSubjectSEQ_EXIST = False
        End If
        ds.Clear()
        ds.Dispose()
    End Function

    Public Sub m31IntakeCourseSubjectSEQ_EXIST(ByVal vIntakeID As String, ByVal vCourseID As String, ByVal vCourseCode As String)
        Dim Ds As New DataSet
        Ds = cls00Connection.getDataSet("Select * from m31CourseSubject where CourseID='" & vCourseID & "' AND CourseCode ='" & vCourseCode & "'")
        If RowCount(Ds) < 0 Then Exit Sub
        Dim Ds1 As New DataSet
        For i = 0 To RowCount(Ds) - 1
            Ds1 = cls00Connection.getDataSet("Select * from m31IntakeCourseSubject where SubjectID='" & GetDsValue(Ds, "SubjectID", i) & "' AND SubjectCode ='" & GetDsValue(Ds, "SubjectCode", i) & "' AND IntakeID='" & vIntakeID & "'")
            If RowCount(Ds1) > 0 Then
                Ds1.Clear()
                Continue For
            End If
            'Insert
            cls00Connection.UpdateData("Insert Into m31IntakeCourseSubject (SeqID,SemesterID,IntakeID,SubjectID,SubjectCode,SubjectName,Description,IndicativeFees,ExamCode,ConductedBy,ConductedByName,EntryStaff,EntryDate) Values ('" & GetDsValue(Ds, "SeqID", i) & "','" & GetDsValue(Ds, "SemesterID", i) & "','" & vIntakeID & "','" & GetDsValue(Ds, "SubjectID", i) & "','" & GetDsValue(Ds, "SubjectCode", i) & "','" & GetDsValue(Ds, "SubjectName", i) & "','" & GetDsValue(Ds, "Description", i) & "','" & Val(GetDsValue(Ds, "Fees", i)) & "','" & GetDsValue(Ds, "ExamCode", i) & "','" & GetDsValue(Ds, "ConductedID", i) & "','" & GetDsValue(Ds, "ConductedName", i) & "','" & vpStaffId & "',Convert(datetime,'" & Now.Date & "',103)) ")
        Next i
        Ds1.Clear()
        Ds.Clear()
        Ds.Dispose()
    End Sub
End Class
