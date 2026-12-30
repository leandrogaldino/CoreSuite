''' <summary>Displays validation feedback from one or more independent sources.</summary>
Public Interface IValidationIndicatorHost
    ''' <summary>Adds or replaces the message for a unique source token. The caller owns the icon.</summary>
    Sub SetValidationIndicator(Source As Object, Icon As System.Drawing.Icon, Message As String)

    ''' <summary>Removes only the message associated with this source token.</summary>
    Sub ClearValidationIndicator(Source As Object)
End Interface
