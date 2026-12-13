Imports System.ComponentModel

''' <summary>Provides the old and proposed pages before a selection change.</summary>
Public NotInheritable Class CTabSelectingEventArgs
    Inherits CancelEventArgs

    Public Sub New(OldPage As CTabPage, NewPage As CTabPage)
        Me.OldPage = OldPage
        Me.NewPage = NewPage
    End Sub

    Public ReadOnly Property OldPage As CTabPage
    Public ReadOnly Property NewPage As CTabPage
End Class
