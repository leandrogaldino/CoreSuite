Imports System.ComponentModel

''' <summary>Identifies the image to remove or the destination of an exported copy.</summary>
Public NotInheritable Class PicturePathEventArgs
    Inherits CancelEventArgs

    Public Sub New(Path As String)
        Me.Path = Path
    End Sub

    Public ReadOnly Property Path As String
End Class
