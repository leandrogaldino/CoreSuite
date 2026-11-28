''' <summary>Application-wide text settings for BusyOverlay.</summary>
Public NotInheritable Class BusyOverlayLocalizationOptions
    Private _CancelButtonText As String = "Cancel"

    Public Property CancelButtonText As String
        Get
            Return _CancelButtonText
        End Get
        Set(value As String)
            _CancelButtonText = If(value, String.Empty)
        End Set
    End Property

    Private _DefaultMessageText As String = "Please wait..."

    Public Property DefaultMessageText As String
        Get
            Return _DefaultMessageText
        End Get
        Set(value As String)
            _DefaultMessageText = If(value, String.Empty)
        End Set
    End Property

    Public Property BusyAccessibleName As String = "Busy"
End Class
