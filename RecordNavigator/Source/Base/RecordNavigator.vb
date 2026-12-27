Imports System.ComponentModel
Imports System.Windows.Forms

''' <summary>Shared WinForms navigation commands for grids and lists. Use on the UI thread.</summary>
<DesignerCategory("Component")>
Public MustInherit Partial Class RecordNavigator
    Inherits Component

    ''' <summary>Gets the shared text settings. Configure these before creating components.</summary>
    Public Shared ReadOnly Property Localization As New RecordNavigatorLocalizationOptions()

    Private _FirstButton As ToolStripButton
    Private _PreviousButton As ToolStripButton
    Private _NextButton As ToolStripButton
    Private _LastButton As ToolStripButton
    Private _PositionLabel As ToolStripLabel
    Private _IsNavigating As Boolean
    Private _IsDisposed As Boolean

    Protected ReadOnly Property IsDisposed As Boolean
        Get
            Return _IsDisposed
        End Get
    End Property

    ''' <summary>Runs before navigation; set CancelEventArgs.Cancel to cancel.</summary>
    <Browsable(False)>
    <DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
    Public Property ActionBeforeMove As Action(Of CancelEventArgs)

    ''' <summary>Runs asynchronously before navigation; may cancel through CancelEventArgs.</summary>
    <Browsable(False)>
    <DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
    Public Property ActionBeforeMoveAsync As Func(Of CancelEventArgs, Task)

    ''' <summary>Runs after the selection has been changed successfully.</summary>
    <Browsable(False)>
    <DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
    Public Property ActionAfterMove As Action

    ''' <summary>Runs asynchronously after the selection has been changed successfully.</summary>
    <Browsable(False)>
    <DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
    Public Property ActionAfterMoveAsync As Func(Of Task)

    ''' <summary>True while a navigation operation is in progress.</summary>
    <Browsable(False)>
    Public ReadOnly Property IsNavigating As Boolean
        Get
            Return _IsNavigating
        End Get
    End Property

    ''' <summary>Optional ToolStripLabel that displays the current position.</summary>
    <Category("Navigation")>
    <Description("ToolStripLabel displaying the current position and total.")>
    Public Property PositionLabel As ToolStripLabel
        Get
            Return _PositionLabel
        End Get
        Set(value As ToolStripLabel)
            ThrowIfDisposed()
            If ReferenceEquals(_PositionLabel, value) Then Return
            _PositionLabel = value
            RefreshButtons()
        End Set
    End Property

    <Category("Navigation")>
    <Description("ToolStripButton that navigates to the first record.")>
    Public Property FirstButton As ToolStripButton
        Get
            Return _FirstButton
        End Get
        Set(value As ToolStripButton)
            ThrowIfDisposed()
            If ReferenceEquals(_FirstButton, value) Then Return
            If _FirstButton IsNot Nothing Then RemoveHandler _FirstButton.Click, AddressOf FirstButton_Click
            _FirstButton = value
            If _FirstButton IsNot Nothing Then AddHandler _FirstButton.Click, AddressOf FirstButton_Click
            RefreshButtons()
        End Set
    End Property

    <Category("Navigation")>
    <Description("ToolStripButton that navigates to the previous record.")>
    Public Property PreviousButton As ToolStripButton
        Get
            Return _PreviousButton
        End Get
        Set(value As ToolStripButton)
            ThrowIfDisposed()
            If ReferenceEquals(_PreviousButton, value) Then Return
            If _PreviousButton IsNot Nothing Then RemoveHandler _PreviousButton.Click, AddressOf PreviousButton_Click
            _PreviousButton = value
            If _PreviousButton IsNot Nothing Then AddHandler _PreviousButton.Click, AddressOf PreviousButton_Click
            RefreshButtons()
        End Set
    End Property

    <Category("Navigation")>
    <Description("ToolStripButton that navigates to the next record.")>
    Public Property NextButton As ToolStripButton
        Get
            Return _NextButton
        End Get
        Set(value As ToolStripButton)
            ThrowIfDisposed()
            If ReferenceEquals(_NextButton, value) Then Return
            If _NextButton IsNot Nothing Then RemoveHandler _NextButton.Click, AddressOf NextButton_Click
            _NextButton = value
            If _NextButton IsNot Nothing Then AddHandler _NextButton.Click, AddressOf NextButton_Click
            RefreshButtons()
        End Set
    End Property

    <Category("Navigation")>
    <Description("ToolStripButton that navigates to the last record.")>
    Public Property LastButton As ToolStripButton
        Get
            Return _LastButton
        End Get
        Set(value As ToolStripButton)
            ThrowIfDisposed()
            If ReferenceEquals(_LastButton, value) Then Return
            If _LastButton IsNot Nothing Then RemoveHandler _LastButton.Click, AddressOf LastButton_Click
            _LastButton = value
            If _LastButton IsNot Nothing Then AddHandler _LastButton.Click, AddressOf LastButton_Click
            RefreshButtons()
        End Set
    End Property

    Protected Sub ThrowIfDisposed()
        If _IsDisposed Then Throw New ObjectDisposedException(Me.GetType().Name)
    End Sub

    Protected Overrides Sub Dispose(disposing As Boolean)
        If disposing AndAlso Not _IsDisposed Then
            _IsDisposed = True
            ActionBeforeMove = Nothing
            ActionBeforeMoveAsync = Nothing
            ActionAfterMove = Nothing
            ActionAfterMoveAsync = Nothing

            If _FirstButton IsNot Nothing Then RemoveHandler _FirstButton.Click, AddressOf FirstButton_Click
            If _PreviousButton IsNot Nothing Then RemoveHandler _PreviousButton.Click, AddressOf PreviousButton_Click
            If _NextButton IsNot Nothing Then RemoveHandler _NextButton.Click, AddressOf NextButton_Click
            If _LastButton IsNot Nothing Then RemoveHandler _LastButton.Click, AddressOf LastButton_Click

            _FirstButton = Nothing
            _PreviousButton = Nothing
            _NextButton = Nothing
            _LastButton = Nothing
            _PositionLabel = Nothing
        End If

        MyBase.Dispose(disposing)
    End Sub
End Class
