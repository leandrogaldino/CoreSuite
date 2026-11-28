''' <summary>Application-wide text settings for ValidationProvider.</summary>
Public NotInheritable Class ValidationProviderLocalizationOptions
    Private Const DefaultRequiredErrorMessage As String = "{0} is required."
    Private _RequiredErrorMessage As String = DefaultRequiredErrorMessage

    Public Property RequiredErrorMessage As String
        Get
            Return _RequiredErrorMessage
        End Get
        Set(value As String)
            _RequiredErrorMessage = If(String.IsNullOrEmpty(value), DefaultRequiredErrorMessage, value)
        End Set
    End Property

    Private Const DefaultMinimumLengthErrorMessage As String = "{0} must contain at least {1} characters."
    Private _MinimumLengthErrorMessage As String = DefaultMinimumLengthErrorMessage

    Public Property MinimumLengthErrorMessage As String
        Get
            Return _MinimumLengthErrorMessage
        End Get
        Set(value As String)
            _MinimumLengthErrorMessage = If(String.IsNullOrEmpty(value), DefaultMinimumLengthErrorMessage, value)
        End Set
    End Property

    Private Const DefaultMaximumLengthErrorMessage As String = "{0} must contain no more than {1} characters."
    Private _MaximumLengthErrorMessage As String = DefaultMaximumLengthErrorMessage

    Public Property MaximumLengthErrorMessage As String
        Get
            Return _MaximumLengthErrorMessage
        End Get
        Set(value As String)
            _MaximumLengthErrorMessage = If(String.IsNullOrEmpty(value), DefaultMaximumLengthErrorMessage, value)
        End Set
    End Property

    Private Const DefaultInvalidFormatErrorMessage As String = "{0} has an invalid format."
    Private _InvalidFormatErrorMessage As String = DefaultInvalidFormatErrorMessage

    Public Property InvalidFormatErrorMessage As String
        Get
            Return _InvalidFormatErrorMessage
        End Get
        Set(value As String)
            _InvalidFormatErrorMessage = If(String.IsNullOrEmpty(value), DefaultInvalidFormatErrorMessage, value)
        End Set
    End Property

    Private Const DefaultComparisonErrorMessage As String = "{0} must match {1}."
    Private _ComparisonErrorMessage As String = DefaultComparisonErrorMessage

    Public Property ComparisonErrorMessage As String
        Get
            Return _ComparisonErrorMessage
        End Get
        Set(value As String)
            _ComparisonErrorMessage = If(String.IsNullOrEmpty(value), DefaultComparisonErrorMessage, value)
        End Set
    End Property

    Private Const DefaultCustomErrorMessage As String = "The value in {0} is invalid."
    Private _CustomErrorMessage As String = DefaultCustomErrorMessage

    Public Property CustomErrorMessage As String
        Get
            Return _CustomErrorMessage
        End Get
        Set(value As String)
            _CustomErrorMessage = If(String.IsNullOrEmpty(value), DefaultCustomErrorMessage, value)
        End Set
    End Property
End Class
