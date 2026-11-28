''' <summary>Application-wide text settings for StatusSelector.</summary>
Public NotInheritable Class StatusSelectorLocalizationOptions
    Private _UnselectedText As String = "Select..."

    Public Property UnselectedText As String
        Get
            Return _UnselectedText
        End Get
        Set(value As String)
            _UnselectedText = If(value, String.Empty)
        End Set
    End Property
End Class
