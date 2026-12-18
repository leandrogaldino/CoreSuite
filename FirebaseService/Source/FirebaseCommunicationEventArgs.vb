Public Enum FirebaseCommunicationStatus
    Connected
    AuthenticationFailed
    Unavailable
    NetworkError
    TimedOut
End Enum

Public NotInheritable Class FirebaseCommunicationEventArgs
    Inherits EventArgs

    Public ReadOnly Property Status As FirebaseCommunicationStatus
    Public ReadOnly Property TimestampUtc As DateTime

    Friend Sub New(Status As FirebaseCommunicationStatus)
        Me.Status = Status
        TimestampUtc = DateTime.UtcNow
    End Sub
End Class
