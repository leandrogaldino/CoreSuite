Imports System.ComponentModel
Imports System.Drawing
Imports System.Drawing.Design
Imports System.Windows.Forms
Imports System.Windows.Forms.Design

''' <summary>
''' Hosts a DataGridViewFilterBox inside a ToolStrip without duplicating its filtering logic.
''' </summary>
<DesignerCategory("Code")>
<ToolStripItemDesignerAvailability(ToolStripItemDesignerAvailability.ToolStrip)>
<DefaultEvent("FilterApplied")>
<DefaultProperty("DataGridView")>
<Description("Hosts a DataGridView filter box in a ToolStrip.")>
Public Class ToolStripDataGridViewFilterBox
    Inherits ToolStripControlHost

    ''' <summary>Initializes a ToolStrip item with a configurable width and height.</summary>
    Public Sub New()
        MyBase.New(New HostedFilterBox())
        FilterBox.AutoSize = False
        AutoSize = False
        Size = DefaultSize
    End Sub

    Protected Overrides ReadOnly Property DefaultSize As Size
        Get
            Return New Size(220, 24)
        End Get
    End Property

    ''' <summary>Gets the hosted control for advanced customization.</summary>
    <Browsable(False), DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
    Public ReadOnly Property FilterBox As DataGridViewFilterBox
        Get
            Return DirectCast(Control, DataGridViewFilterBox)
        End Get
    End Property

    ''' <summary>Gets the same application-wide text settings used by DataGridViewFilterBox.</summary>
    <Browsable(False), DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
    Public Shared ReadOnly Property Localization As DataGridViewFilterBoxLocalizationOptions
        Get
            Return DataGridViewFilterBox.Localization
        End Get
    End Property

    <Category("Appearance"), DefaultValue(GetType(Color), ""), Description("The button background while the pointer is over it. Empty uses the default color.")>
    Public Property ButtonMouseOverBackColor As Color
        Get
            Return FilterBox.ButtonMouseOverBackColor
        End Get
        Set(Value As Color)
            FilterBox.ButtonMouseOverBackColor = Value
        End Set
    End Property

    <Category("Appearance"), DefaultValue(GetType(Color), ""), Description("The button background while it is pressed. Empty uses the default color.")>
    Public Property ButtonMouseDownBackColor As Color
        Get
            Return FilterBox.ButtonMouseDownBackColor
        End Get
        Set(Value As Color)
            FilterBox.ButtonMouseDownBackColor = Value
        End Set
    End Property

    ''' <summary>
    ''' Gets or sets the <see cref="DataGridView"/> whose data source is filtered by this control.
    ''' </summary>
    ''' <value>The target grid, or <see langword="Nothing"/> when no grid is associated.</value>
    <Category("DataGridViewFilterBox")>
    <Description("Defines the DataGridView whose data source is filtered by this control.")>
    Public Property DataGridView As DataGridView
        Get
            Return FilterBox.DataGridView
        End Get
        Set(Value As DataGridView)
            FilterBox.DataGridView = Value
        End Set
    End Property

    ''' <summary>
    ''' Gets or sets an optional <see cref="System.Windows.Forms.BindingSource"/> that takes precedence over the grid's current data source.
    ''' </summary>
    ''' <value>
    ''' The explicit binding source to filter, or <see langword="Nothing"/> to resolve the source from <see cref="DataGridView"/>.
    ''' </value>
    <Browsable(False)>
    <DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
    Public Property BindingSource As BindingSource
        Get
            Return FilterBox.BindingSource
        End Get
        Set(Value As BindingSource)
            FilterBox.BindingSource = Value
        End Set
    End Property

    ''' <summary>
    ''' Gets the columns included in filtering.
    ''' </summary>
    ''' <value>A collection of data column, grid column, or data property names. When empty, compatible visible columns are selected automatically.</value>
    <Category("DataGridViewFilterBox")>
    <Description("Defines the columns included in filtering. When empty, compatible visible columns are selected automatically.")>
    <DesignerSerializationVisibility(DesignerSerializationVisibility.Content)>
    <Editor(GetType(DataGridViewFilterColumnCollectionEditor), GetType(UITypeEditor))>
    Public ReadOnly Property FilterColumns As DataGridViewFilterColumnCollection
        Get
            Return FilterBox.FilterColumns
        End Get
    End Property

    ''' <summary>
    ''' Gets the columns excluded from automatic or explicit filtering.
    ''' </summary>
    ''' <value>A collection of data column, grid column, or data property names that must not participate in filtering.</value>
    <Category("DataGridViewFilterBox")>
    <Description("Defines the columns excluded from automatic or explicit filtering.")>
    <DesignerSerializationVisibility(DesignerSerializationVisibility.Content)>
    <Editor(GetType(DataGridViewFilterColumnCollectionEditor), GetType(UITypeEditor))>
    Public ReadOnly Property IgnoredColumns As DataGridViewFilterColumnCollection
        Get
            Return FilterBox.IgnoredColumns
        End Get
    End Property

    ''' <summary>
    ''' Gets or sets how filter requests are processed.
    ''' </summary>
    ''' <value>One of the <see cref="DataGridViewFilterMode"/> values. The default is <see cref="DataGridViewFilterMode.Automatic"/>.</value>
    <Category("DataGridViewFilterBox")>
    <DefaultValue(DataGridViewFilterMode.Automatic)>
    <Description("Defines whether filtering is automatic, local-only, or delegated to the application.")>
    Public Property FilterMode As DataGridViewFilterMode
        Get
            Return FilterBox.FilterMode
        End Get
        Set(Value As DataGridViewFilterMode)
            FilterBox.FilterMode = Value
        End Set
    End Property

    ''' <summary>
    ''' Gets or sets how entered text is matched during local filtering.
    ''' </summary>
    ''' <value>One of the <see cref="DataGridViewFilterSearchMode"/> values. The default is <see cref="DataGridViewFilterSearchMode.Contains"/>.</value>
    <Category("DataGridViewFilterBox")>
    <DefaultValue(DataGridViewFilterSearchMode.Contains)>
    <Description("Defines whether local filtering contains, starts with, ends with, or exactly matches the entered text.")>
    Public Property SearchMode As DataGridViewFilterSearchMode
        Get
            Return FilterBox.SearchMode
        End Get
        Set(Value As DataGridViewFilterSearchMode)
            FilterBox.SearchMode = Value
        End Set
    End Property

    ''' <summary>
    ''' Gets or sets the debounce interval, in milliseconds, used before processing entered text.
    ''' </summary>
    ''' <value>A positive number of milliseconds. The default is <c>300</c>.</value>
    <Category("DataGridViewFilterBox")>
    <DefaultValue(300)>
    <Description("Defines the debounce interval, in milliseconds, used before processing entered text.")>
    Public Property FilterInterval As Integer
        Get
            Return FilterBox.FilterInterval
        End Get
        Set(Value As Integer)
            FilterBox.FilterInterval = Value
        End Set
    End Property

    ''' <summary>
    ''' Gets or sets the minimum number of characters required before filtering begins.
    ''' </summary>
    ''' <value>A positive number of characters. The default is <c>1</c>.</value>
    <Category("DataGridViewFilterBox")>
    <DefaultValue(1)>
    <Description("Defines the minimum number of characters required before filtering begins.")>
    Public Property MinimumCharacters As Integer
        Get
            Return FilterBox.MinimumCharacters
        End Get
        Set(Value As Integer)
            FilterBox.MinimumCharacters = Value
        End Set
    End Property

    ''' <summary>
    ''' Gets or sets a value indicating whether filtering is enabled.
    ''' </summary>
    ''' <value><see langword="True"/> to process entered text; otherwise, <see langword="False"/>. The default is <see langword="True"/>.</value>
    <Category("DataGridViewFilterBox")>
    <DefaultValue(True)>
    <Description("Determines whether entered text is processed as a filter.")>
    Public Property FilterEnabled As Boolean
        Get
            Return FilterBox.FilterEnabled
        End Get
        Set(Value As Boolean)
            FilterBox.FilterEnabled = Value
        End Set
    End Property

    ''' <summary>
    ''' Gets or sets a value indicating whether local text comparisons are case-sensitive.
    ''' </summary>
    ''' <value><see langword="True"/> for case-sensitive matching; otherwise, <see langword="False"/>. The default is <see langword="False"/>.</value>
    ''' <remarks>Local filtering temporarily applies this value to the target <see cref="DataTable.CaseSensitive"/> property and restores its original value when the filter is cleared.</remarks>
    <Category("DataGridViewFilterBox")>
    <DefaultValue(False)>
    <Description("Determines whether local text comparisons are case-sensitive.")>
    Public Property CaseSensitive As Boolean
        Get
            Return FilterBox.CaseSensitive
        End Get
        Set(Value As Boolean)
            FilterBox.CaseSensitive = Value
        End Set
    End Property

    ''' <summary>
    ''' Gets or sets a value indicating whether hidden grid columns participate in automatic filtering.
    ''' </summary>
    ''' <value><see langword="True"/> to include hidden columns; otherwise, <see langword="False"/>. The default is <see langword="False"/>.</value>
    <Category("DataGridViewFilterBox")>
    <DefaultValue(False)>
    <Description("Determines whether hidden DataGridView columns participate in automatic filtering.")>
    Public Property IncludeHiddenColumns As Boolean
        Get
            Return FilterBox.IncludeHiddenColumns
        End Get
        Set(Value As Boolean)
            FilterBox.IncludeHiddenColumns = Value
        End Set
    End Property

    ''' <summary>
    ''' Gets or sets a value indicating whether a clear button is displayed inside the text box while it contains text.
    ''' </summary>
    ''' <value><see langword="True"/> to display the clear button; otherwise, <see langword="False"/>. The default is <see langword="True"/>.</value>
    <Category("DataGridViewFilterBox")>
    <DefaultValue(True)>
    <Description("Determines whether a clear button is displayed inside the text box while it contains text.")>
    Public Property ShowClearButton As Boolean
        Get
            Return FilterBox.ShowClearButton
        End Get
        Set(Value As Boolean)
            FilterBox.ShowClearButton = Value
        End Set
    End Property

    ''' <summary>
    ''' Gets or sets the optional image displayed by the clear button.
    ''' </summary>
    ''' <value>An image used by the clear button, or <see langword="Nothing"/> to draw the built-in close glyph.</value>
    <Category("DataGridViewFilterBox")>
    <Description("Defines the optional image displayed by the clear button. The built-in close glyph is used when no image is assigned.")>
    <DefaultValue(CType(Nothing, Object))>
    Public Property ClearButtonImage As Image
        Get
            Return FilterBox.ClearButtonImage
        End Get
        Set(Value As Image)
            FilterBox.ClearButtonImage = Value
        End Set
    End Property

    ''' <summary>
    ''' Gets a value indicating whether this control currently owns an active local filter.
    ''' </summary>
    ''' <value><see langword="True"/> when a local expression is active; otherwise, <see langword="False"/>.</value>
    <Browsable(False)>
    <DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
    Public ReadOnly Property IsFilterApplied As Boolean
        Get
            Return FilterBox.IsFilterApplied
        End Get
    End Property

    ''' <summary>
    ''' Gets the complete local filter expression most recently assigned by this control.
    ''' </summary>
    ''' <value>The combined local filter expression, or an empty string when no local filter is active.</value>
    <Browsable(False)>
    <DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
    Public ReadOnly Property LastFilterExpression As String
        Get
            Return FilterBox.LastFilterExpression
        End Get
    End Property

    ''' <summary>Gets or sets the native cue banner displayed when the control is empty and unfocused.</summary>
    <Localizable(True), Category("Appearance"), Description("Text shown when the control is empty and does not have focus.")>
    Public Property PlaceholderText As String
        Get
            Return FilterBox.PlaceholderText
        End Get
        Set(Value As String)
            FilterBox.PlaceholderText = Value
        End Set
    End Property

    ''' <summary>Gets or sets the text inset on each side, in logical pixels at 96 DPI.</summary>
    <DefaultValue(5), Category("Layout"), Description("Space between the text and each side of the edit area, in logical pixels (96 DPI).")>
    Public Property HorizontalPadding As Integer
        Get
            Return FilterBox.HorizontalPadding
        End Get
        Set(Value As Integer)
            FilterBox.HorizontalPadding = Value
        End Set
    End Property

    ''' <summary>Gets or sets additional top and bottom text padding in multiline mode, in logical pixels at 96 DPI.</summary>
    <DefaultValue(0), Category("Layout"), Description("Additional space above and below the text in multiline mode, in logical pixels (96 DPI).")>
    Public Property VerticalPadding As Integer
        Get
            Return FilterBox.VerticalPadding
        End Get
        Set(Value As Integer)
            FilterBox.VerticalPadding = Value
        End Set
    End Property

    ''' <summary>Gets or sets the normal outer border color. Empty uses the default border color.</summary>
    <DefaultValue(GetType(Color), ""), Category("Appearance"), Description("Normal border color (full outline for FixedSingle, bottom edge for Fixed3D). Empty uses the system border color.")>
    Public Property BorderColor As Color
        Get
            Return FilterBox.BorderColor
        End Get
        Set(Value As Color)
            FilterBox.BorderColor = Value
        End Set
    End Property

    ''' <summary>Gets or sets the outer border color when the text box has keyboard focus.</summary>
    <DefaultValue(GetType(Color), "Highlight"), Category("Appearance"), Description("Focused border color (full outline for FixedSingle, bottom edge for Fixed3D). Empty uses the normal border color.")>
    Public Property FocusedBorderColor As Color
        Get
            Return FilterBox.FocusedBorderColor
        End Get
        Set(Value As Color)
            FilterBox.FocusedBorderColor = Value
        End Set
    End Property

    Private Function ShouldSerializePlaceholderText() As Boolean
        Return Not String.Equals(PlaceholderText, If(Localization.DefaultPlaceholderText, String.Empty), StringComparison.Ordinal)
    End Function

    Private Sub ResetPlaceholderText()
        PlaceholderText = Localization.DefaultPlaceholderText
    End Sub

    <Browsable(True), Category("Appearance"), DefaultValue(BorderStyle.Fixed3D), Description("Specifies the border style of the hosted text box.")>
    Public Property BorderStyle As BorderStyle
        Get
            Return FilterBox.BorderStyle
        End Get
        Set(Value As BorderStyle)
            FilterBox.BorderStyle = Value
        End Set
    End Property

    <Browsable(True), Category("Appearance"), DefaultValue(HorizontalAlignment.Left), Description("Specifies the horizontal alignment of the text.")>
    Public Shadows Property TextAlign As HorizontalAlignment
        Get
            Return FilterBox.TextAlign
        End Get
        Set(Value As HorizontalAlignment)
            FilterBox.TextAlign = Value
        End Set
    End Property

    <Browsable(True), Category("Behavior"), DefaultValue(False), Description("Determines whether the user can modify the text.")>
    Public Property [ReadOnly] As Boolean
        Get
            Return FilterBox.ReadOnly
        End Get
        Set(Value As Boolean)
            FilterBox.ReadOnly = Value
        End Set
    End Property

    <Browsable(True), Category("Behavior"), DefaultValue(32767), Description("Specifies the maximum number of characters the user can enter.")>
    Public Property MaxLength As Integer
        Get
            Return FilterBox.MaxLength
        End Get
        Set(Value As Integer)
            FilterBox.MaxLength = Value
        End Set
    End Property

    <Browsable(True), Category("Behavior"), DefaultValue(CharacterCasing.Normal), Description("Specifies how the text box modifies the case of entered characters.")>
    Public Property CharacterCasing As CharacterCasing
        Get
            Return FilterBox.CharacterCasing
        End Get
        Set(Value As CharacterCasing)
            FilterBox.CharacterCasing = Value
        End Set
    End Property

    <Browsable(True), Category("Behavior"), DefaultValue(True), Description("Enables standard text editing shortcuts.")>
    Public Property ShortcutsEnabled As Boolean
        Get
            Return FilterBox.ShortcutsEnabled
        End Get
        Set(Value As Boolean)
            FilterBox.ShortcutsEnabled = Value
        End Set
    End Property

    <Browsable(True), Category("Behavior"), DefaultValue(True), Description("Determines whether selection is hidden when the text box loses focus.")>
    Public Property HideSelection As Boolean
        Get
            Return FilterBox.HideSelection
        End Get
        Set(Value As Boolean)
            FilterBox.HideSelection = Value
        End Set
    End Property

    <Browsable(True), Category("Behavior"), DefaultValue(False), Description("Determines whether the text box supports multiple lines.")>
    Public Property Multiline As Boolean
        Get
            Return FilterBox.Multiline
        End Get
        Set(Value As Boolean)
            FilterBox.Multiline = Value
        End Set
    End Property

    <Browsable(True), Category("Behavior"), DefaultValue(True), Description("Determines whether multiline text wraps automatically.")>
    Public Property WordWrap As Boolean
        Get
            Return FilterBox.WordWrap
        End Get
        Set(Value As Boolean)
            FilterBox.WordWrap = Value
        End Set
    End Property

    <Browsable(True), Category("Appearance"), DefaultValue(ScrollBars.None), Description("Specifies the scroll bars displayed by a multiline text box.")>
    Public Property ScrollBars As ScrollBars
        Get
            Return FilterBox.ScrollBars
        End Get
        Set(Value As ScrollBars)
            FilterBox.ScrollBars = Value
        End Set
    End Property

    <Browsable(False), DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
    Public ReadOnly Property TextLength As Integer
        Get
            Return FilterBox.TextLength
        End Get
    End Property

    <Browsable(False), DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
    Public Property SelectedText As String
        Get
            Return FilterBox.SelectedText
        End Get
        Set(Value As String)
            FilterBox.SelectedText = Value
        End Set
    End Property

    <Browsable(False), DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
    Public Property SelectionStart As Integer
        Get
            Return FilterBox.SelectionStart
        End Get
        Set(Value As Integer)
            FilterBox.SelectionStart = Value
        End Set
    End Property

    <Browsable(False), DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
    Public Property SelectionLength As Integer
        Get
            Return FilterBox.SelectionLength
        End Get
        Set(Value As Integer)
            FilterBox.SelectionLength = Value
        End Set
    End Property

    ''' <summary>Applies the current text immediately without waiting for the debounce interval.</summary>
    Public Function ApplyFilter() As Boolean
        Return FilterBox.ApplyFilter()
    End Function

    ''' <summary>Clears the text and the active filter, and cancels pending custom requests.</summary>
    Public Sub ClearFilter()
        FilterBox.ClearFilter()
    End Sub

    ''' <summary>Reapplies the current filter using the latest source and configuration.</summary>
    Public Function RefreshFilter() As Boolean
        Return FilterBox.RefreshFilter()
    End Function

    ''' <summary>Selects all text in the hosted filter box.</summary>
    Public Sub SelectAll()
        FilterBox.SelectAll()
    End Sub

    ''' <summary>
    ''' Occurs when custom filtering is requested or automatic local filtering is unavailable.
    ''' </summary>
    ''' <remarks>Use the supplied cancellation token to stop asynchronous work when a newer request replaces the current one.</remarks>
    <Category("DataGridViewFilterBox")>
    <Description("Occurs when custom filtering is requested or automatic local filtering is unavailable.")>
    Public Event FilterRequested As EventHandler(Of FilterRequestedEventArgs)

    ''' <summary>
    ''' Occurs after a local filter expression has been applied successfully.
    ''' </summary>
    <Category("DataGridViewFilterBox")>
    <Description("Occurs after a local filter expression has been applied successfully.")>
    Public Event FilterApplied As EventHandler(Of FilterAppliedEventArgs)

    ''' <summary>
    ''' Occurs after an active local or custom filter is cleared.
    ''' </summary>
    <Category("DataGridViewFilterBox")>
    <Description("Occurs after an active local or custom filter is cleared.")>
    Public Event FilterCleared As EventHandler

    ''' <summary>
    ''' Occurs when a local filter cannot be resolved or applied.
    ''' </summary>
    <Category("DataGridViewFilterBox")>
    <Description("Occurs when a local filter cannot be resolved or applied.")>
    Public Event FilterFailed As EventHandler(Of FilterFailedEventArgs)

    Protected Overrides Sub OnSubscribeControlEvents(C As Control)
        MyBase.OnSubscribeControlEvents(C)
        Dim Hosted As DataGridViewFilterBox = DirectCast(C, DataGridViewFilterBox)
        AddHandler Hosted.FilterRequested, AddressOf OnHostedFilterRequested
        AddHandler Hosted.FilterApplied, AddressOf OnHostedFilterApplied
        AddHandler Hosted.FilterCleared, AddressOf OnHostedFilterCleared
        AddHandler Hosted.FilterFailed, AddressOf OnHostedFilterFailed
    End Sub

    Protected Overrides Sub OnUnsubscribeControlEvents(C As Control)
        Dim Hosted As DataGridViewFilterBox = DirectCast(C, DataGridViewFilterBox)
        RemoveHandler Hosted.FilterRequested, AddressOf OnHostedFilterRequested
        RemoveHandler Hosted.FilterApplied, AddressOf OnHostedFilterApplied
        RemoveHandler Hosted.FilterCleared, AddressOf OnHostedFilterCleared
        RemoveHandler Hosted.FilterFailed, AddressOf OnHostedFilterFailed
        MyBase.OnUnsubscribeControlEvents(C)
    End Sub

    Protected Overridable Sub OnFilterRequested(E As FilterRequestedEventArgs)
        RaiseEvent FilterRequested(Me, E)
    End Sub

    Private Sub OnHostedFilterRequested(Sender As Object, E As FilterRequestedEventArgs)
        OnFilterRequested(E)
    End Sub

    Protected Overridable Sub OnFilterApplied(E As FilterAppliedEventArgs)
        RaiseEvent FilterApplied(Me, E)
    End Sub

    Private Sub OnHostedFilterApplied(Sender As Object, E As FilterAppliedEventArgs)
        OnFilterApplied(E)
    End Sub

    Protected Overridable Sub OnFilterCleared(E As EventArgs)
        RaiseEvent FilterCleared(Me, E)
    End Sub

    Private Sub OnHostedFilterCleared(Sender As Object, E As EventArgs)
        OnFilterCleared(E)
    End Sub

    Protected Overridable Sub OnFilterFailed(E As FilterFailedEventArgs)
        RaiseEvent FilterFailed(Me, E)
    End Sub

    Private Sub OnHostedFilterFailed(Sender As Object, E As FilterFailedEventArgs)
        OnFilterFailed(E)
    End Sub

    ' Keep Enter and Escape in the hosted editor when the existing filter box
    ' handles them. Otherwise ToolStrip or form dialog navigation may intercept them.
    Private NotInheritable Class HostedFilterBox
        Inherits DataGridViewFilterBox

        Protected Overrides Function IsInputKey(KeyData As Keys) As Boolean
            Select Case KeyData And Keys.KeyCode
                Case Keys.Enter
                    If Not Multiline Then Return True
                Case Keys.Escape
                    If TextLength > 0 Then Return True
            End Select
            Return MyBase.IsInputKey(KeyData)
        End Function
    End Class

End Class