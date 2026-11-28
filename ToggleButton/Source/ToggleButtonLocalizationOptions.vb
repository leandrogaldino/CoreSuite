''' <summary>Application-wide text settings for ToggleButton.</summary>
Public NotInheritable Class ToggleButtonLocalizationOptions
    Private _CheckedText As String = "ON"

    Public Property CheckedText As String
        Get
            Return _CheckedText
        End Get
        Set(value As String)
            _CheckedText = If(value, String.Empty)
        End Set
    End Property

    Private _UncheckedText As String = "OFF"

    Public Property UncheckedText As String
        Get
            Return _UncheckedText
        End Get
        Set(value As String)
            _UncheckedText = If(value, String.Empty)
        End Set
    End Property
End Class
