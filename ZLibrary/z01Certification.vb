
Public Class z01Certification
    Public Function CertificationMasterSel_Exist(ByVal TYPE As String) As Boolean
        CertificationMasterSel_Exist = False
        Dim DS As New DataSet
        DS = cls00Connection.getDataSet("SELECT * FROM m01CertificationMaster WHERE CertType='" & cls00Regional.String_Filter(cls00Regional.Nothing_toString(TYPE)) & "'", vpConnStr)
        If DS.Tables(0).Rows.Count > 0 Then
            CertificationMasterSel_Exist = True
        End If
        DS.Clear()
        DS.Dispose()
    End Function
End Class
