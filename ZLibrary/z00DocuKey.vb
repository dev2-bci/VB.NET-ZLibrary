Public Class z00DocuKey
    Public Sub New()
        ' Initialize without param
    End Sub
    Public Sub New(ByVal pDocuID As String, ByVal pDocuType As String)
        ' Initialize with param
        DocuID = pDocuID
        DocuType = pDocuType
    End Sub

    Private _DocuID As String
    Public Property DocuID() As String
        Get
            Return _DocuID
        End Get
        Set(ByVal value As String)
            _DocuID = value
        End Set
    End Property
    Private _DocuSubID As String
    Public Property DocuSubID() As String
        Get
            Return _DocuSubID
        End Get
        Set(ByVal value As String)
            _DocuSubID = value
        End Set
    End Property
    Private _DocuType As String
    Public Property DocuType() As String
        Get
            Return _DocuType
        End Get
        Set(ByVal value As String)
            _DocuType = value
        End Set
    End Property
    Private _DocuSubType As String
    Public Property DocuSubType() As String
        Get
            Return _DocuSubType
        End Get
        Set(ByVal value As String)
            _DocuSubType = value
        End Set
    End Property
    Private _DocuCode As String
    Public Property DocuCode() As String
        Get
            Return _DocuCode
        End Get
        Set(ByVal value As String)
            _DocuCode = value
        End Set
    End Property
End Class
