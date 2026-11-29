Imports System.ComponentModel
Imports System.Drawing
Imports System.Threading
Imports System.Windows.Forms
''' <summary>
''' Blocks an existing Windows Forms control with a customizable busy surface while one or more operations are active.
''' </summary>
''' <remarks>
''' Add the component to a form, assign <see cref="TargetControl"/>, and use <see cref="RunAsync(Func(Of CancellationToken, Task), CancellationToken)"/>, <see cref="BeginOperation"/>, or <see cref="ShowOverlay"/>. The target remains unchanged and the overlay is created only at run time.
''' </remarks>
<DefaultEvent("CancellationRequested")>
<DefaultProperty("TargetControl")>
<Description("Blocks an existing Windows Forms control with a customizable animated busy overlay.")>
<DesignerCategory("Component")>
<Designer(GetType(BusyOverlayDesigner))>
Partial Public Class BusyOverlay
    Inherits Component

    ''' <summary>Gets the shared text settings. Configure these before creating components.</summary>
    Public Shared ReadOnly Property Localization As New BusyOverlayLocalizationOptions()

    ''' <summary>Gets the defaults copied by new components. Configure at application startup.</summary>
    Public Shared ReadOnly Property Defaults As New BusyOverlayDefaultOptions()

    Private Const CategoryName As String = "BusyOverlay"
    Private ReadOnly _CancellationSources As New HashSet(Of CancellationTokenSource)
    Private _TargetControl As Control
    Private _ObservedScrollableParent As ScrollableControl
    Private _View As BusyOverlayView
    Private _Enabled As Boolean = True
    Private _ManualBusy As Boolean
    Private _OperationDisplayRequested As Boolean
    Private _OverlaySurfaceShown As Boolean
    Private _ActiveOperationCount As Integer
    Private _IsDisposed As Boolean
    Private _OverlayShownAt As DateTimeOffset?
    Private _MessageText As String = Localization.DefaultMessageText
    Private _DetailText As String = String.Empty
    Private _MessageFont As Font = SystemFonts.MessageBoxFont
    Private _DetailFont As Font = SystemFonts.MessageBoxFont
    Private _MessageForeColor As Color = SystemColors.WindowText
    Private _DetailForeColor As Color = SystemColors.GrayText
    Private _OverlayColor As Color = SystemColors.Control
    Private _OverlayOpacity As Integer = 190
    Private _CaptureTarget As Boolean = True
    Private _ShowContentPanel As Boolean = True
    Private _ContentBackColor As Color = SystemColors.Window
    Private _ContentOpacity As Integer = 245
    Private _ContentBorderColor As Color = SystemColors.ControlDark
    Private _ContentBorderThickness As Integer
    Private _ContentCornerRadius As Integer = 8
    Private _ContentPadding As Integer = 20
    Private _ContentSpacing As Integer = 10
    Private _ContentMaximumWidth As Integer = 420
    Private _IndicatorStyle As BusyOverlayIndicatorStyle = BusyOverlayIndicatorStyle.Spinner
    Private _CustomControl As UserControl
    Private ReadOnly _CustomControlFactory As Func(Of UserControl)
    Private _DefaultCustomControl As UserControl
    Private _IndicatorColor As Color = SystemColors.Highlight
    Private _IndicatorTrackColor As Color = SystemColors.ControlDark
    Private _IndicatorSize As Integer = 32
    Private _IndicatorThickness As Integer = 4
    Private _AnimationInterval As Integer = 20
    Private _ProgressBarWidth As Integer = 220
    Private _ProgressBarHeight As Integer = 8
    Private _ProgressMinimum As Integer
    Private _ProgressMaximum As Integer = 100
    Private _ProgressValue As Integer
    Private _ShowProgressPercentage As Boolean = True
    Private _AllowCancellation As Boolean
    Private _CancelButtonSize As New Size(90, 30)
    Private _UseWaitCursor As Boolean = True
    Private _BlockKeyboardInput As Boolean = True
    Private _OperationDisplayDelay As Integer = 150
    Private _MinimumOperationDisplayTime As Integer = 300
    Private _RestoreFocusControl As Control
    ''' <summary>
    ''' Initializes a new instance of the <see cref="BusyOverlay"/> class.
    ''' </summary>
    Public Sub New()
        Me.New(UseApplicationDefaults:=True)
    End Sub

    Friend Sub New(UseApplicationDefaults As Boolean)
        If Not UseApplicationDefaults Then Return
        _CustomControlFactory = Defaults.CustomControlFactory
        _Enabled = Defaults.Enabled
        _DetailText = Defaults.DetailText
        _MessageFont = Defaults.MessageFont
        _DetailFont = Defaults.DetailFont
        _MessageForeColor = Defaults.MessageForeColor
        _DetailForeColor = Defaults.DetailForeColor
        _OverlayColor = Defaults.OverlayColor
        _OverlayOpacity = Defaults.OverlayOpacity
        _CaptureTarget = Defaults.CaptureTarget
        _ShowContentPanel = Defaults.ShowContentPanel
        _ContentBackColor = Defaults.ContentBackColor
        _ContentOpacity = Defaults.ContentOpacity
        _ContentBorderColor = Defaults.ContentBorderColor
        _ContentBorderThickness = Defaults.ContentBorderThickness
        _ContentCornerRadius = Defaults.ContentCornerRadius
        _ContentPadding = Defaults.ContentPadding
        _ContentSpacing = Defaults.ContentSpacing
        _ContentMaximumWidth = Defaults.ContentMaximumWidth
        _IndicatorStyle = Defaults.IndicatorStyle
        _IndicatorColor = Defaults.IndicatorColor
        _IndicatorTrackColor = Defaults.IndicatorTrackColor
        _IndicatorSize = Defaults.IndicatorSize
        _IndicatorThickness = Defaults.IndicatorThickness
        _AnimationInterval = Defaults.AnimationInterval
        _ProgressBarWidth = Defaults.ProgressBarWidth
        _ProgressBarHeight = Defaults.ProgressBarHeight
        _ProgressMinimum = Defaults.ProgressMinimum
        _ProgressMaximum = Defaults.ProgressMaximum
        _ShowProgressPercentage = Defaults.ShowProgressPercentage
        _AllowCancellation = Defaults.AllowCancellation
        _CancelButtonSize = Defaults.CancelButtonSize
        _UseWaitCursor = Defaults.UseWaitCursor
        _BlockKeyboardInput = Defaults.BlockKeyboardInput
        _OperationDisplayDelay = Defaults.OperationDisplayDelay
        _MinimumOperationDisplayTime = Defaults.MinimumOperationDisplayTime
        _ProgressValue = Math.Max(_ProgressMinimum, Math.Min(_ProgressMaximum, 0))
    End Sub
    ''' <summary>
    ''' Initializes a new instance of the <see cref="BusyOverlay"/> class and adds it to the specified component container.
    ''' </summary>
    ''' <param name="container">The container that owns the component.</param>
    Public Sub New(container As IContainer)
        Me.New()
        If container Is Nothing Then Throw New ArgumentNullException("container")
        container.Add(Me)
    End Sub
    ''' <summary>
    ''' Detaches the target, cancels active cancellable operations, and releases the run-time overlay surface.
    ''' </summary>
    ''' <param name="disposing"><see langword="True"/> to release managed resources; otherwise, <see langword="False"/>.</param>
    Protected Overrides Sub Dispose(disposing As Boolean)
        If disposing AndAlso Not _IsDisposed Then
            _IsDisposed = True
            For Each CancellationSource As CancellationTokenSource In _CancellationSources.ToArray()
                Try
                    CancellationSource.Cancel()
                Catch ex As ObjectDisposedException
                Catch ex As AggregateException
                End Try
            Next
            _CancellationSources.Clear()
            _ManualBusy = False
            _OperationDisplayRequested = False
            _ActiveOperationCount = 0
            DetachTargetControl()
            DisposeOverlayView()
            If _DefaultCustomControl IsNot Nothing Then
                _DefaultCustomControl.Dispose()
                _DefaultCustomControl = Nothing
            End If
        End If
        MyBase.Dispose(disposing)
    End Sub
    Private ReadOnly Property IsInDesignMode As Boolean
        Get
            Return LicenseManager.UsageMode = LicenseUsageMode.Designtime OrElse (Site IsNot Nothing AndAlso Site.DesignMode)
        End Get
    End Property
End Class
