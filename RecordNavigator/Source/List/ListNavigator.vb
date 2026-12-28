Imports System.ComponentModel

''' <summary>Navigates a caller-owned list. Call RefreshButtons after changing the list externally.</summary>
Public Partial Class ListNavigator(Of T)
    Inherits RecordNavigator

    Private _ItemsProvider As Func(Of IReadOnlyList(Of T))
    Private _KeySelector As Func(Of T, Object)
    Private _CurrentIndex As Integer = -1
    Private _CurrentKey As Object

    Public Sub New()
    End Sub

    Public Sub New(Container As IContainer)
        If Container Is Nothing Then Throw New ArgumentNullException(NameOf(Container))
        Container.Add(Me)
    End Sub

    ''' <summary>Returns the current collection, including replacements made by a confirmation callback.</summary>
    <Browsable(False), DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
    Public Property ItemsProvider As Func(Of IReadOnlyList(Of T))
        Get
            Return _ItemsProvider
        End Get
        Set(Value As Func(Of IReadOnlyList(Of T)))
            ThrowIfDisposed()
            If ReferenceEquals(_ItemsProvider, Value) Then Return
            _ItemsProvider = Value
            ClearSelection()
        End Set
    End Property

    ''' <summary>Optional stable, unique identity for items that may be copied or reordered.</summary>
    <Browsable(False), DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
    Public Property KeySelector As Func(Of T, Object)
        Get
            Return _KeySelector
        End Get
        Set(Value As Func(Of T, Object))
            ThrowIfDisposed()
            If ReferenceEquals(_KeySelector, Value) Then Return
            _KeySelector = Value
            ClearSelection()
        End Set
    End Property

    ''' <summary>Zero-based position in navigation order, or -1. With a grid this is not the source list index.</summary>
    <Browsable(False)>
    Public ReadOnly Property CurrentIndex As Integer
        Get
            Return _CurrentIndex
        End Get
    End Property

    <Browsable(False)>
    Public ReadOnly Property CurrentItem As T
        Get
            Dim Items = GetItems()
            Dim Index = ResolveIndex(Items, _CurrentIndex, _CurrentKey)
            Return If(Index < 0, Nothing, Items(Index))
        End Get
    End Property

    ''' <summary>Selects a visible key without navigation callbacks. A missing key clears selection.</summary>
    Public Function SelectKey(Key As Object) As Boolean
        ThrowIfDisposed()
        _VisibleItems = Nothing
        _CurrentIndex = FindKey(GetItems(), Key)
        _CurrentKey = Key
        RefreshButtons()
        Return _CurrentIndex >= 0
    End Function

    ''' <summary>Gets an item by zero-based navigation index, in grid order when bound.</summary>
    Public Function GetItemAt(Index As Integer) As T
        ThrowIfDisposed()
        Dim Items = GetItems()
        If Items Is Nothing OrElse Index < 0 OrElse Index >= Items.Count Then Throw New ArgumentOutOfRangeException(NameOf(Index))
        Return Items(Index)
    End Function

    ''' <summary>Synchronizes selection without invoking navigation callbacks. Use -1 for a draft.</summary>
    Public Sub SelectIndex(Index As Integer)
        ThrowIfDisposed()
        If Index = -1 Then
            ClearSelection()
            Return
        End If
        _CurrentKey = GetKey(GetItemAt(Index))
        _CurrentIndex = Index
        RefreshButtons()
    End Sub

    Public Overrides Sub ClearSelection()
        If IsDisposed Then Return
        _CurrentIndex = -1
        _CurrentKey = Nothing
        RefreshButtons()
    End Sub

    Protected Overrides Sub ReadState(ByRef CurrentPosition As Integer, ByRef Total As Integer)
        Dim Rows = If(UsesGrid, New List(Of Integer), Nothing)
        Dim Items = GetItems(Rows)
        Total = If(Items Is Nothing, 0, Items.Count)
        _CurrentIndex = ResolveIndex(Items, _CurrentIndex, _CurrentKey)
        If _CurrentIndex < 0 Then _CurrentKey = Nothing
        CurrentPosition = _CurrentIndex + 1
        If Rows IsNot Nothing Then SyncGrid(Rows)
    End Sub

    Protected Overrides Sub Dispose(disposing As Boolean)
        If disposing Then
            DetachGrid()
            _RowKeySelector = Nothing
            _ItemsProvider = Nothing
            _KeySelector = Nothing
            _CurrentKey = Nothing
            _CurrentIndex = -1
        End If
        MyBase.Dispose(disposing)
    End Sub
End Class
