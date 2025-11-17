Public Class z19Setup

    Public Property v19Setup As Hashtable = New Hashtable()

    Public Sub New()

        Dim tempDs As DataSet = cls00Connection.getDataSet("Select * From m19Setup where 1 = 1")
        Dim colName As String = ""
        For i = 0 To tempDs.Tables(0).Columns.Count - 1
            colName = tempDs.Tables(0).Columns(i).ColumnName
            v19Setup.Add(colName, GetDsValue(tempDs, colName))
        Next
    End Sub

End Class
