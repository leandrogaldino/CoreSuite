Imports System.ComponentModel
Imports System.Windows.Forms

Public Partial Class ListNavigator(Of T)
    Private _Grid As DataGridView
    Private _RowKeySelector As Func(Of DataGridViewRow, Object)
    Private _SelectionColumn As String
    Private _RefreshQueued As Boolean
    Private _SelectingRow As Boolean
    Private _VisibleItems As IReadOnlyList(Of T)

    ''' <summary>Optional source of visible rows and their order. Set RowKeySelector to enable binding.</summary>
    ''' <remarks>
    ''' The navigator drives selection and configures single, full-row selection. Only visible,
    ''' non-placeholder rows matching the supplied list participate. Setting Nothing restores list order.
    ''' Assign on the UI thread. Keep the grid source stable while confirming a move.
    ''' </remarks>
    <Browsable(False), DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
    Public Property DataGridView As DataGridView
        Get
            Return _Grid
        End Get
        Set(Value As DataGridView)
            ThrowIfDisposed()
            If ReferenceEquals(_Grid, Value) Then Return
            If Value IsNot Nothing AndAlso (Value.IsDisposed OrElse Value.Disposing) Then Throw New ObjectDisposedException(NameOf(Value))
            DetachGrid()
            If Value IsNot Nothing Then
                Value.MultiSelect = False
                Value.SelectionMode = DataGridViewSelectionMode.FullRowSelect
                _Grid = Value
                AddHandler Value.DataBindingComplete, AddressOf QueueGridRefresh
                AddHandler Value.RowsAdded, AddressOf QueueGridRefresh
                AddHandler Value.RowsRemoved, AddressOf QueueGridRefresh
                AddHandler Value.Sorted, AddressOf QueueGridRefresh
                AddHandler Value.RowStateChanged, AddressOf RowStateChanged
                AddHandler Value.HandleCreated, AddressOf QueueGridRefresh
                AddHandler Value.Disposed, AddressOf GridDisposed
            End If
            RefreshButtons()
        End Set
    End Property

    ''' <summary>Returns the same stable, unique key as KeySelector for a grid row.</summary>
    <Browsable(False), DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
    Public Property RowKeySelector As Func(Of DataGridViewRow, Object)
        Get
            Return _RowKeySelector
        End Get
        Set(Value As Func(Of DataGridViewRow, Object))
            ThrowIfDisposed()
            _RowKeySelector = Value
            RefreshButtons()
        End Set
    End Property

    ''' <summary>Preferred column name for CurrentCell. Defaults to the first visible column.</summary>
    <DefaultValue(GetType(String), Nothing)>
    Public Property SelectionColumn As String
        Get
            Return _SelectionColumn
        End Get
        Set(Value As String)
            ThrowIfDisposed()
            _SelectionColumn = Value
            RefreshButtons()
        End Set
    End Property

    Private ReadOnly Property UsesGrid As Boolean
        Get
            Return _Grid IsNot Nothing AndAlso _RowKeySelector IsNot Nothing AndAlso Not _Grid.Disposing AndAlso Not _Grid.IsDisposed
        End Get
    End Property

    Private Function GetItems(Optional Rows As List(Of Integer) = Nothing) As IReadOnlyList(Of T)
        ' ReadState rebuilds the view. CurrentItem and PrepareMove can reuse the same order.
        If Rows Is Nothing AndAlso _VisibleItems IsNot Nothing Then Return _VisibleItems
        _VisibleItems = Nothing
        Dim Items = _ItemsProvider?.Invoke()
        If Not UsesGrid OrElse Items Is Nothing OrElse Items.Count = 0 Then Return Items

        Dim ByKey As New Dictionary(Of Object, T)(Items.Count)
        For Each Item In Items
            ByKey.Add(GetKey(Item), Item)
        Next

        Dim Result As New List(Of T)
        For Each Row As DataGridViewRow In _Grid.Rows
            If Row.IsNewRow OrElse Not Row.Visible Then Continue For
            Dim Key = _RowKeySelector(Row)
            Dim Item As T = Nothing
            If Key Is Nothing OrElse Not ByKey.TryGetValue(Key, Item) Then Continue For
            Result.Add(Item)
            Rows?.Add(Row.Index)
        Next
        If Rows IsNot Nothing Then _VisibleItems = Result
        Return Result
    End Function

    Private Sub SyncGrid(Rows As List(Of Integer))
        If _SelectingRow OrElse Not UsesGrid Then Return
        _SelectingRow = True
        Try
            If _CurrentIndex < 0 Then
                _Grid.ClearSelection()
                _Grid.CurrentCell = Nothing
            Else
                Dim RowIndex = Rows(_CurrentIndex)
                DataGridViewNavigator.SelectRow(_Grid, RowIndex, SelectionColumn)
                DataGridViewNavigator.EnsureVisibleRow(_Grid, RowIndex)
            End If
        Finally
            _SelectingRow = False
        End Try
    End Sub

    Private Sub RowStateChanged(Sender As Object, E As DataGridViewRowStateChangedEventArgs)
        If (E.StateChanged And DataGridViewElementStates.Visible) <> 0 Then QueueGridRefresh(Sender, E)
    End Sub

    ' Rebinding may temporarily remove every row. Wait until the grid can change CurrentCell.
    Private Sub QueueGridRefresh(Sender As Object, E As EventArgs)
        _VisibleItems = Nothing
        If Not UsesGrid OrElse IsNavigating OrElse _RefreshQueued OrElse Not _Grid.IsHandleCreated Then Return
        Dim Grid = _Grid
        _RefreshQueued = True
        Grid.BeginInvoke(New Action(Sub()
                                        If Not ReferenceEquals(_Grid, Grid) Then Return
                                        _RefreshQueued = False
                                        If UsesGrid AndAlso Not IsNavigating Then RefreshButtons()
                                    End Sub))
    End Sub

    Private Sub GridDisposed(Sender As Object, E As EventArgs)
        DetachGrid()
        RefreshButtons()
    End Sub

    Private Sub DetachGrid()
        If _Grid Is Nothing Then Return
        RemoveHandler _Grid.DataBindingComplete, AddressOf QueueGridRefresh
        RemoveHandler _Grid.RowsAdded, AddressOf QueueGridRefresh
        RemoveHandler _Grid.RowsRemoved, AddressOf QueueGridRefresh
        RemoveHandler _Grid.Sorted, AddressOf QueueGridRefresh
        RemoveHandler _Grid.RowStateChanged, AddressOf RowStateChanged
        RemoveHandler _Grid.HandleCreated, AddressOf QueueGridRefresh
        RemoveHandler _Grid.Disposed, AddressOf GridDisposed
        _VisibleItems = Nothing
        _Grid = Nothing
        _RefreshQueued = False
    End Sub
End Class
