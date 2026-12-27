Imports System.Windows.Forms

Public Partial Class DataGridViewNavigator

    Private Function HasUsableGrid() As Boolean
        Return _DataGridView IsNot Nothing AndAlso Not _DataGridView.IsDisposed AndAlso Not _DataGridView.Disposing
    End Function

    Private Function GetSelectedRowIndex() As Integer
        If Not HasUsableGrid() Then Return -1

        ' ClearSelection can leave a current cell even though no record is selected.
        Dim Selected = _DataGridView.SelectedRows
        If Selected.Count = 0 Then Return -1
        Dim Index As Integer = Selected(0).Index
        Return If(CanNavigateToRow(Index), Index, -1)
    End Function

    ''' <summary>Clears the current record and cancels any pending selection after a removal.</summary>
    Public Overrides Sub ClearSelection()
        If IsDisposed OrElse Not HasUsableGrid() Then Return
        _PendingSelectionRestoreIndex = -1
        _DataGridView.ClearSelection()
        _DataGridView.CurrentCell = Nothing
        RefreshButtons()
    End Sub

    Private Function CanNavigateToRow(RowIndex As Integer) As Boolean
        If Not HasUsableGrid() Then Return False
        If RowIndex < 0 OrElse RowIndex >= _DataGridView.Rows.Count Then Return False

        Dim Row As DataGridViewRow = _DataGridView.Rows(RowIndex)
        Return Not Row.IsNewRow AndAlso Row.Visible
    End Function

    ''' <summary>Scrolls the attached grid to make the specified row visible.</summary>
    Public Sub EnsureVisibleRow(RowToShow As Integer)
        If Not HasUsableGrid() Then Return
        EnsureVisibleRow(_DataGridView, RowToShow)
    End Sub

    ''' <summary>Scrolls a grid to make the specified row visible, when possible.</summary>
    Public Shared Sub EnsureVisibleRow(Grid As DataGridView, RowToShow As Integer)
        If Grid Is Nothing Then Throw New ArgumentNullException(NameOf(Grid))
        If Grid.IsDisposed OrElse Grid.Disposing Then Return
        If RowToShow < 0 OrElse RowToShow >= Grid.Rows.Count Then Return

        Dim Row As DataGridViewRow = Grid.Rows(RowToShow)
        If Row.IsNewRow OrElse Not Row.Visible OrElse Row.Displayed OrElse Row.Frozen Then Return
        If Not Grid.IsHandleCreated Then Return

        Grid.FirstDisplayedScrollingRowIndex = RowToShow
    End Sub

    Protected Overrides Sub ReadState(ByRef CurrentPosition As Integer, ByRef Total As Integer)
        If Not HasUsableGrid() Then Return
        Dim CurrentIndex = GetSelectedRowIndex()
        For Index As Integer = 0 To _DataGridView.Rows.Count - 1
            If Not CanNavigateToRow(Index) Then Continue For
            Total += 1
            If Index = CurrentIndex Then CurrentPosition = Total
        Next
    End Sub
End Class
