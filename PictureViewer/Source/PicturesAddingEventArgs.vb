Imports System.ComponentModel

''' <summary>Allows the host to cancel a toolbar selection or replace the selected paths before insertion.</summary>
Public NotInheritable Class PicturesAddingEventArgs
    Inherits CancelEventArgs

    Public Sub New(Paths As String())
        If Paths Is Nothing Then Throw New ArgumentNullException(NameOf(Paths))
        Me.Paths = Paths
    End Sub

    Public Property Paths As String()
End Class
