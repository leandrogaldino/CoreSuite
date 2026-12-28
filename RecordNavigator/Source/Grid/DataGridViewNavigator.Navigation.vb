Imports System.Windows.Forms

Public Partial Class DataGridViewNavigator
    Protected Overrides Function PrepareMove(TargetPosition As Integer) As Func(Of Boolean)
        If Not HasUsableGrid() Then Return Nothing
        Dim RowIndex As Integer = -1
        For Index As Integer = 0 To _DataGridView.Rows.Count - 1
            If Not CanNavigateToRow(Index) Then Continue For
            TargetPosition -= 1
            If TargetPosition = 0 Then
                RowIndex = Index
                Exit For
            End If
        Next
        If RowIndex < 0 Then Return Nothing

        Dim Grid As DataGridView = _DataGridView
        Dim Source As Object = Grid.DataSource
        Dim Binding As BindingSource = TryCast(Source, BindingSource)
        Dim BindingDataSource As Object = Binding?.DataSource
        Dim BindingDataMember As String = Binding?.DataMember
        Dim OriginalTarget As DataGridViewRow = Grid.Rows(RowIndex)
        Dim TargetItem As Object = OriginalTarget.DataBoundItem

        ' Preserve the source record so a change during an Await is not overwritten.
        ' SelectionChanged event counts can change during ordinary rebinding too.
        Dim OriginIndex As Integer = GetSelectedRowIndex()
        Dim OriginRow As DataGridViewRow = If(OriginIndex >= 0, Grid.Rows(OriginIndex), Nothing)
        Dim OriginItem As Object = OriginRow?.DataBoundItem

        Return Function()
                   If Not HasUsableGrid() OrElse Not ReferenceEquals(_DataGridView, Grid) OrElse
                      Not ReferenceEquals(Grid.DataSource, Source) Then Return False
                   If Binding IsNot Nothing AndAlso
                      (Not ReferenceEquals(Binding.DataSource, BindingDataSource) OrElse
                       Binding.DataMember <> BindingDataMember) Then Return False
                   If Not OriginStillCurrent(Grid, OriginRow, OriginItem) Then Return False

                   Dim DestinationIndex = FindOriginalTargetIndex(Grid, OriginalTarget, TargetItem)
                   If DestinationIndex < 0 OrElse GetSelectedRowIndex() = DestinationIndex Then Return False
                   SelectRow(Grid, DestinationIndex)
                   EnsureVisibleRow(Grid, DestinationIndex)
                   Return True
               End Function
    End Function

    Protected Overrides Sub OnNavigationFinished()
        QueueSelectionRestore()
    End Sub

    Private Function OriginStillCurrent(Grid As DataGridView, OriginalRow As DataGridViewRow, OriginalItem As Object) As Boolean
        Dim CurrentIndex As Integer = GetSelectedRowIndex()
        If OriginalRow Is Nothing Then Return CurrentIndex < 0
        If CurrentIndex < 0 Then Return False
        Dim CurrentRow As DataGridViewRow = Grid.Rows(CurrentIndex)
        Return SameRecord(OriginalRow, OriginalItem, CurrentRow)
    End Function

    Private Function FindOriginalTargetIndex(Grid As DataGridView, OriginalRow As DataGridViewRow, OriginalItem As Object) As Integer
        For Index As Integer = 0 To Grid.Rows.Count - 1
            If Not CanNavigateToRow(Index) Then Continue For
            If SameRecord(OriginalRow, OriginalItem, Grid.Rows(Index)) Then Return Index
        Next
        Return -1
    End Function

    Private Shared Function SameRecord(OriginalRow As DataGridViewRow, OriginalItem As Object, CandidateRow As DataGridViewRow) As Boolean
        If OriginalItem Is Nothing Then
            ' The row instance is the identity of an unbound row.
            Return ReferenceEquals(OriginalRow, CandidateRow)
        End If

        Dim CandidateItem As Object = CandidateRow.DataBoundItem
        If CandidateItem Is Nothing Then Return False
        If TypeOf OriginalItem Is DataRowView Then
            Dim CandidateView As DataRowView = TryCast(CandidateItem, DataRowView)
            Return CandidateView IsNot Nothing AndAlso ReferenceEquals(DirectCast(OriginalItem, DataRowView).Row, CandidateView.Row)
        End If
        If OriginalItem.GetType().IsValueType OrElse TypeOf OriginalItem Is String Then
            Return Object.Equals(OriginalItem, CandidateItem)
        End If
        Return ReferenceEquals(OriginalItem, CandidateItem)
    End Function

    Friend Shared Sub SelectRow(grid As DataGridView, rowIndex As Integer, Optional ColumnName As String = Nothing)
        Dim Row As DataGridViewRow = grid.Rows(rowIndex)
        Dim CellToSelect As DataGridViewCell = Nothing

        If Not String.IsNullOrEmpty(ColumnName) AndAlso grid.Columns.Contains(ColumnName) AndAlso grid.Columns(ColumnName).Visible Then
            CellToSelect = Row.Cells(ColumnName)
        Else
            For Each Cell As DataGridViewCell In Row.Cells
                If Cell.Visible Then
                    CellToSelect = Cell
                    Exit For
                End If
            Next
        End If

        ' First update CurrentCell, which also synchronizes the CurrencyManager.
        ' Clearing the selection before this can leave CurrentRow stale.
        If CellToSelect IsNot Nothing AndAlso Not ReferenceEquals(grid.CurrentCell, CellToSelect) Then
            grid.CurrentCell = CellToSelect
        End If
        Row.Selected = True
    End Sub
End Class
