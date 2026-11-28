''' <summary>Application-wide text settings for DataGridViewNavigator.</summary>
Public NotInheritable Class DataGridViewNavigatorLocalizationOptions
    Private _PositionFormat As String = "{0} of {1}"

    Public Property PositionFormat As String
        Get
            Return _PositionFormat
        End Get
        Set(value As String)
            If value Is Nothing Then Throw New ArgumentNullException(NameOf(value))
            String.Format(value, 0, 0)
            _PositionFormat = value
        End Set
    End Property
End Class
