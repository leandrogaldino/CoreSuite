''' <summary>Application-wide text settings for PictureViewer.</summary>
Public NotInheritable Class PictureViewerLocalizationOptions
    Private _CounterMask As String = "{0}/{1}"

    Public Property CounterMask As String
        Get
            Return _CounterMask
        End Get
        Set(value As String)
            _CounterMask = If(value, String.Empty)
        End Set
    End Property

    Public Property FirstToolTipText As String = "First"

    Public Property PreviousToolTipText As String = "Previous"

    Public Property NextToolTipText As String = "Next"

    Public Property LastToolTipText As String = "Last"

    Public Property IncludeToolTipText As String = "Include"

    Public Property RemoveToolTipText As String = "Remove"

    Public Property SaveToolTipText As String = "Save"

    Public Property OpenDialogTitle As String = "Select images"

    Public Property SaveDialogTitle As String = "Save image"

    Public Property DefaultFileName As String = "Picture"

    Public Property ErrorTitle As String = "Error"

    Public Property ImageFilesLabel As String = "Image files"

    Public Property AllFilesLabel As String = "All files"

    Public Property JpegImageLabel As String = "JPEG image"

    Public Property PngImageLabel As String = "PNG image"

    Public Property BitmapImageLabel As String = "Bitmap image"

    Public Property UnavailableText As String = "Image unavailable"

    Public Property ZoomTitle As String = "Image preview"
End Class
