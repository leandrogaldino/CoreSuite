Imports System.Windows.Forms

Public Partial Class DataGridViewNavigator

    Private Sub AttachGrid(Grid As DataGridView)
        AddHandler Grid.DataSourceChanged, AddressOf DataGridView_DataSourceChanged
        AddHandler Grid.DataBindingComplete, AddressOf DataGridView_DataBindingComplete
        AddHandler Grid.SelectionChanged, AddressOf DataGridView_SelectionChanged
        AddHandler Grid.RowsAdded, AddressOf DataGridView_RowsAdded
        AddHandler Grid.RowsRemoved, AddressOf DataGridView_RowsRemoved
        AddHandler Grid.RowStateChanged, AddressOf DataGridView_RowStateChanged
        AddHandler Grid.Sorted, AddressOf DataGridView_Sorted
        AddHandler Grid.Disposed, AddressOf DataGridView_Disposed
        AddHandler Grid.HandleCreated, AddressOf DataGridView_HandleCreated
    End Sub

    Private Sub DetachGrid(Grid As DataGridView)
        If Grid Is Nothing Then Return

        RemoveHandler Grid.DataSourceChanged, AddressOf DataGridView_DataSourceChanged
        RemoveHandler Grid.DataBindingComplete, AddressOf DataGridView_DataBindingComplete
        RemoveHandler Grid.SelectionChanged, AddressOf DataGridView_SelectionChanged
        RemoveHandler Grid.RowsAdded, AddressOf DataGridView_RowsAdded
        RemoveHandler Grid.RowsRemoved, AddressOf DataGridView_RowsRemoved
        RemoveHandler Grid.RowStateChanged, AddressOf DataGridView_RowStateChanged
        RemoveHandler Grid.Sorted, AddressOf DataGridView_Sorted
        RemoveHandler Grid.Disposed, AddressOf DataGridView_Disposed
        RemoveHandler Grid.HandleCreated, AddressOf DataGridView_HandleCreated
    End Sub

    Private Sub GridStructureChanged(sender As Object)
        If Not ReferenceEquals(sender, _DataGridView) OrElse IsDisposed Then Return
        RefreshButtons()
    End Sub

    Private Sub DataGridView_DataSourceChanged(sender As Object, e As EventArgs)
        If ReferenceEquals(sender, _DataGridView) Then _PendingSelectionRestoreIndex = -1
        GridStructureChanged(sender)
    End Sub

    Private Sub DataGridView_DataBindingComplete(sender As Object, e As DataGridViewBindingCompleteEventArgs)
        GridStructureChanged(sender)
        If ReferenceEquals(sender, _DataGridView) Then QueueSelectionRestore()
    End Sub

    Private Sub DataGridView_HandleCreated(sender As Object, e As EventArgs)
        If ReferenceEquals(sender, _DataGridView) Then QueueSelectionRestore()
    End Sub

    Private Sub DataGridView_RowsAdded(sender As Object, e As DataGridViewRowsAddedEventArgs)
        GridStructureChanged(sender)
    End Sub

    Private Sub DataGridView_RowsRemoved(sender As Object, e As DataGridViewRowsRemovedEventArgs)
        If ReferenceEquals(sender, _DataGridView) Then RequestSelectionRestore(e.RowIndex)
        GridStructureChanged(sender)
    End Sub

    Private Sub DataGridView_RowStateChanged(sender As Object, e As DataGridViewRowStateChangedEventArgs)
        If (e.StateChanged And DataGridViewElementStates.Visible) <> DataGridViewElementStates.None Then
            GridStructureChanged(sender)
        End If
    End Sub

    Private Sub DataGridView_Sorted(sender As Object, e As EventArgs)
        GridStructureChanged(sender)
    End Sub

    Private Sub DataGridView_SelectionChanged(sender As Object, e As EventArgs)
        If Not ReferenceEquals(sender, _DataGridView) OrElse IsDisposed Then Return
        RefreshButtons()
    End Sub

    Private Sub DataGridView_Disposed(sender As Object, e As EventArgs)
        If Not ReferenceEquals(sender, _DataGridView) Then Return
        DetachGrid(_DataGridView)
        _GridGeneration += 1
        _PendingSelectionRestoreIndex = -1
        _SelectionRestoreQueued = False
        _DataGridView = Nothing
        RefreshButtons()
    End Sub

End Class
