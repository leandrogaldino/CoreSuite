''' <summary>Application-wide text settings for LookupBox.</summary>
Public NotInheritable Class LookupBoxLocalizationOptions
    Private _LoadingText As String = "Searching..."

    Public Property LoadingText As String
        Get
            Return _LoadingText
        End Get
        Set(value As String)
            _LoadingText = If(value, String.Empty)
        End Set
    End Property

    Private _NoResultsText As String = "No results found."

    Public Property NoResultsText As String
        Get
            Return _NoResultsText
        End Get
        Set(value As String)
            _NoResultsText = If(value, String.Empty)
        End Set
    End Property

    Private _SearchErrorText As String = "Unable to load results."

    Public Property SearchErrorText As String
        Get
            Return _SearchErrorText
        End Get
        Set(value As String)
            _SearchErrorText = If(value, String.Empty)
        End Set
    End Property

    Private _SearchNotConfiguredText As String = "Search provider is not configured."

    Public Property SearchNotConfiguredText As String
        Get
            Return _SearchNotConfiguredText
        End Get
        Set(value As String)
            _SearchNotConfiguredText = If(value, String.Empty)
        End Set
    End Property

    Private _CharactersRemainingText As String = "Enter {0} more character(s)."

    Public Property CharactersRemainingText As String
        Get
            Return _CharactersRemainingText
        End Get
        Set(value As String)
            _CharactersRemainingText = If(value, String.Empty)
        End Set
    End Property

    Private _ResultColumnHeaderText As String = "Result"

    Public Property ResultColumnHeaderText As String
        Get
            Return _ResultColumnHeaderText
        End Get
        Set(value As String)
            _ResultColumnHeaderText = If(value, String.Empty)
        End Set
    End Property

    Public Property ClearTextAccessibleName As String = "Clear lookup text"

    Public Property CancelSearchAccessibleName As String = "Cancel lookup search"

    Public Property ClearSelectionAccessibleName As String = "Clear selected lookup item"
End Class
