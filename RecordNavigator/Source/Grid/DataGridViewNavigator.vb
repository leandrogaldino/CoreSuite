Imports System.ComponentModel
Imports System.Windows.Forms

''' <summary>
''' Provides first, previous, next and last row navigation for a DataGridView.
''' </summary>
''' <remarks>
''' Assign the grid and the desired ToolStrip items in the designer or in code.
''' Attaching a grid sets MultiSelect=False and SelectionMode=FullRowSelect.
''' All public members must be used on the WinForms UI thread.
''' </remarks>
<DesignerCategory("Component")>
Public Partial Class DataGridViewNavigator
    Inherits RecordNavigator

    Private _DataGridView As DataGridView

    ' Pending selection recovery following a row removal.
    Private _PendingSelectionRestoreIndex As Integer = -1
    Private _SelectionRestoreQueued As Boolean
    Private _GridGeneration As Integer

    Public Sub New()
    End Sub

    ''' <summary>Creates the component inside a design-time or runtime container.</summary>
    Public Sub New(Container As IContainer)
        Me.New()
        If Container Is Nothing Then Throw New ArgumentNullException(NameOf(Container))
        Container.Add(Me)
    End Sub

    ''' <summary>The grid navigated by this component.</summary>
    <Category("Navigation")>
    <Description("DataGridView used for record navigation.")>
    Public Property DataGridView As DataGridView
        Get
            Return _DataGridView
        End Get
        Set(value As DataGridView)
            ThrowIfDisposed()
            If ReferenceEquals(_DataGridView, value) Then Return
            If value IsNot Nothing AndAlso (value.IsDisposed OrElse value.Disposing) Then
                Throw New ObjectDisposedException(NameOf(value))
            End If

            DetachGrid(_DataGridView)
            _GridGeneration += 1
            _PendingSelectionRestoreIndex = -1
            _SelectionRestoreQueued = False
            _DataGridView = Nothing

            If value IsNot Nothing Then
                value.MultiSelect = False
                value.SelectionMode = DataGridViewSelectionMode.FullRowSelect
                _DataGridView = value
                AttachGrid(value)
            End If

            RefreshButtons()
        End Set
    End Property

    Protected Overrides Sub Dispose(disposing As Boolean)
        If disposing AndAlso Not IsDisposed Then
            DetachGrid(_DataGridView)
            _DataGridView = Nothing
        End If
        MyBase.Dispose(disposing)
    End Sub
End Class
