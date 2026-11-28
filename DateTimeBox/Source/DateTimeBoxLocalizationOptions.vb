''' <summary>Application-wide text settings for DateTimeBox.</summary>
Public NotInheritable Class DateTimeBoxLocalizationOptions
    ''' <summary>Overrides the time label. Nothing uses the editor culture.</summary>
    Public Property TimeLabelText As String

    Private _OKButtonText As String = "OK"

    Public Property OKButtonText As String
        Get
            Return _OKButtonText
        End Get
        Set(value As String)
            _OKButtonText = If(value, String.Empty)
        End Set
    End Property

    ''' <summary>Overrides the cancel caption. Nothing uses the editor culture.</summary>
    Public Property CancelButtonText As String
End Class
