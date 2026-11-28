''' <summary>Application-wide text settings for PasswordBox.</summary>
Public NotInheritable Class PasswordBoxLocalizationOptions
    Private _ChangePasswordToolTipText As String = "Change password"

    Public Property ChangePasswordToolTipText As String
        Get
            Return _ChangePasswordToolTipText
        End Get
        Set(value As String)
            _ChangePasswordToolTipText = If(value, String.Empty)
        End Set
    End Property

    Private _ShowPasswordToolTipText As String = "Show password"

    Public Property ShowPasswordToolTipText As String
        Get
            Return _ShowPasswordToolTipText
        End Get
        Set(value As String)
            _ShowPasswordToolTipText = If(value, String.Empty)
        End Set
    End Property

    Private _HidePasswordToolTipText As String = "Hide password"

    Public Property HidePasswordToolTipText As String
        Get
            Return _HidePasswordToolTipText
        End Get
        Set(value As String)
            _HidePasswordToolTipText = If(value, String.Empty)
        End Set
    End Property
End Class
