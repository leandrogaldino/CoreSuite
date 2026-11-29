Imports System.Drawing
Imports System.Windows.Forms

''' <summary>Application-wide initial settings for new BusyOverlay instances.</summary>
Public NotInheritable Class BusyOverlayDefaultOptions
    ' A detached component supplies the same factory values and validation as an instance.
    Private ReadOnly _Template As New BusyOverlay(UseApplicationDefaults:=False)

    Friend Sub New()
    End Sub

    ''' <summary>Creates a new, unparented indicator for each overlay that needs one.</summary>
    Public Property CustomControlFactory As Func(Of UserControl)

    Public Property Enabled As Boolean
        Get
            Return _Template.Enabled
        End Get
        Set(value As Boolean)
            _Template.Enabled = value
        End Set
    End Property

    Public Property DetailText As String
        Get
            Return _Template.DetailText
        End Get
        Set(value As String)
            _Template.DetailText = value
        End Set
    End Property

    Public Property MessageFont As Font
        Get
            Return _Template.MessageFont
        End Get
        Set(value As Font)
            _Template.MessageFont = value
        End Set
    End Property

    Public Property DetailFont As Font
        Get
            Return _Template.DetailFont
        End Get
        Set(value As Font)
            _Template.DetailFont = value
        End Set
    End Property

    Public Property MessageForeColor As Color
        Get
            Return _Template.MessageForeColor
        End Get
        Set(value As Color)
            _Template.MessageForeColor = value
        End Set
    End Property

    Public Property DetailForeColor As Color
        Get
            Return _Template.DetailForeColor
        End Get
        Set(value As Color)
            _Template.DetailForeColor = value
        End Set
    End Property

    Public Property OverlayColor As Color
        Get
            Return _Template.OverlayColor
        End Get
        Set(value As Color)
            _Template.OverlayColor = value
        End Set
    End Property

    Public Property OverlayOpacity As Integer
        Get
            Return _Template.OverlayOpacity
        End Get
        Set(value As Integer)
            _Template.OverlayOpacity = value
        End Set
    End Property

    Public Property CaptureTarget As Boolean
        Get
            Return _Template.CaptureTarget
        End Get
        Set(value As Boolean)
            _Template.CaptureTarget = value
        End Set
    End Property

    Public Property ShowContentPanel As Boolean
        Get
            Return _Template.ShowContentPanel
        End Get
        Set(value As Boolean)
            _Template.ShowContentPanel = value
        End Set
    End Property

    Public Property ContentBackColor As Color
        Get
            Return _Template.ContentBackColor
        End Get
        Set(value As Color)
            _Template.ContentBackColor = value
        End Set
    End Property

    Public Property ContentOpacity As Integer
        Get
            Return _Template.ContentOpacity
        End Get
        Set(value As Integer)
            _Template.ContentOpacity = value
        End Set
    End Property

    Public Property ContentBorderColor As Color
        Get
            Return _Template.ContentBorderColor
        End Get
        Set(value As Color)
            _Template.ContentBorderColor = value
        End Set
    End Property

    Public Property ContentBorderThickness As Integer
        Get
            Return _Template.ContentBorderThickness
        End Get
        Set(value As Integer)
            _Template.ContentBorderThickness = value
        End Set
    End Property

    Public Property ContentCornerRadius As Integer
        Get
            Return _Template.ContentCornerRadius
        End Get
        Set(value As Integer)
            _Template.ContentCornerRadius = value
        End Set
    End Property

    Public Property ContentPadding As Integer
        Get
            Return _Template.ContentPadding
        End Get
        Set(value As Integer)
            _Template.ContentPadding = value
        End Set
    End Property

    Public Property ContentSpacing As Integer
        Get
            Return _Template.ContentSpacing
        End Get
        Set(value As Integer)
            _Template.ContentSpacing = value
        End Set
    End Property

    Public Property ContentMaximumWidth As Integer
        Get
            Return _Template.ContentMaximumWidth
        End Get
        Set(value As Integer)
            _Template.ContentMaximumWidth = value
        End Set
    End Property

    Public Property IndicatorStyle As BusyOverlayIndicatorStyle
        Get
            Return _Template.IndicatorStyle
        End Get
        Set(value As BusyOverlayIndicatorStyle)
            _Template.IndicatorStyle = value
        End Set
    End Property

    Public Property IndicatorColor As Color
        Get
            Return _Template.IndicatorColor
        End Get
        Set(value As Color)
            _Template.IndicatorColor = value
        End Set
    End Property

    Public Property IndicatorTrackColor As Color
        Get
            Return _Template.IndicatorTrackColor
        End Get
        Set(value As Color)
            _Template.IndicatorTrackColor = value
        End Set
    End Property

    Public Property IndicatorSize As Integer
        Get
            Return _Template.IndicatorSize
        End Get
        Set(value As Integer)
            _Template.IndicatorSize = value
        End Set
    End Property

    Public Property IndicatorThickness As Integer
        Get
            Return _Template.IndicatorThickness
        End Get
        Set(value As Integer)
            _Template.IndicatorThickness = value
        End Set
    End Property

    Public Property AnimationInterval As Integer
        Get
            Return _Template.AnimationInterval
        End Get
        Set(value As Integer)
            _Template.AnimationInterval = value
        End Set
    End Property

    Public Property ProgressBarWidth As Integer
        Get
            Return _Template.ProgressBarWidth
        End Get
        Set(value As Integer)
            _Template.ProgressBarWidth = value
        End Set
    End Property

    Public Property ProgressBarHeight As Integer
        Get
            Return _Template.ProgressBarHeight
        End Get
        Set(value As Integer)
            _Template.ProgressBarHeight = value
        End Set
    End Property

    Public Property ProgressMinimum As Integer
        Get
            Return _Template.ProgressMinimum
        End Get
        Set(value As Integer)
            _Template.ProgressMinimum = value
        End Set
    End Property

    Public Property ProgressMaximum As Integer
        Get
            Return _Template.ProgressMaximum
        End Get
        Set(value As Integer)
            _Template.ProgressMaximum = value
        End Set
    End Property

    Public Property ShowProgressPercentage As Boolean
        Get
            Return _Template.ShowProgressPercentage
        End Get
        Set(value As Boolean)
            _Template.ShowProgressPercentage = value
        End Set
    End Property

    Public Property AllowCancellation As Boolean
        Get
            Return _Template.AllowCancellation
        End Get
        Set(value As Boolean)
            _Template.AllowCancellation = value
        End Set
    End Property

    Public Property CancelButtonSize As Size
        Get
            Return _Template.CancelButtonSize
        End Get
        Set(value As Size)
            _Template.CancelButtonSize = value
        End Set
    End Property

    Public Property UseWaitCursor As Boolean
        Get
            Return _Template.UseWaitCursor
        End Get
        Set(value As Boolean)
            _Template.UseWaitCursor = value
        End Set
    End Property

    Public Property BlockKeyboardInput As Boolean
        Get
            Return _Template.BlockKeyboardInput
        End Get
        Set(value As Boolean)
            _Template.BlockKeyboardInput = value
        End Set
    End Property

    Public Property OperationDisplayDelay As Integer
        Get
            Return _Template.OperationDisplayDelay
        End Get
        Set(value As Integer)
            _Template.OperationDisplayDelay = value
        End Set
    End Property

    Public Property MinimumOperationDisplayTime As Integer
        Get
            Return _Template.MinimumOperationDisplayTime
        End Get
        Set(value As Integer)
            _Template.MinimumOperationDisplayTime = value
        End Set
    End Property
End Class
