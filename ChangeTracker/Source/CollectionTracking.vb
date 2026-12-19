Option Strict On
Imports System.Collections.ObjectModel
Imports System.Collections.Specialized
Imports System.ComponentModel
Imports System.Runtime.CompilerServices

''' <summary>Ordered, immutable rows of scalar values captured by ChangeTracker.TrackCollection.</summary>
Public NotInheritable Class CollectionSnapshot
    Inherits ReadOnlyCollection(Of IReadOnlyList(Of Object))

    Friend Sub New(Rows As List(Of IReadOnlyList(Of Object)))
        MyBase.New(Rows)
    End Sub

    Public Overrides Function Equals(Obj As Object) As Boolean
        Dim Other = TryCast(Obj, CollectionSnapshot)
        If Other Is Nothing OrElse Count <> Other.Count Then Return False
        For Index As Integer = 0 To Count - 1
            If Not Me(Index).SequenceEqual(Other(Index)) Then Return False
        Next
        Return True
    End Function

    Public Overrides Function GetHashCode() As Integer
        Dim Hash = Count
        For Each Row In Me
            Hash = (Hash << 5) Xor (Hash >> 27) Xor Row.Count
            For Each Value In Row
                Hash = (Hash << 5) Xor (Hash >> 27) Xor If(Value Is Nothing, 0, Value.GetHashCode())
            Next
        Next
        Return Hash
    End Function
End Class

Friend NotInheritable Class CollectionTracking
    Private ReadOnly _Source As Func(Of IEnumerable)
    Private ReadOnly _Values As Func(Of Object, Object())
    Private ReadOnly _Refresh As Action
    Private _Observed As IEnumerable
    Private _Items As New HashSet(Of INotifyPropertyChanged)(New ReferenceComparer())

    Friend Sub New(Source As Func(Of IEnumerable), Values As Func(Of Object, Object()), Refresh As Action)
        _Source = Source
        _Values = Values
        _Refresh = Refresh
    End Sub

    Friend Function Capture() As CollectionSnapshot
        Dim Source = _Source()
        Dim Rows As New List(Of IReadOnlyList(Of Object))
        Dim Items As New HashSet(Of INotifyPropertyChanged)(_Items.Comparer)
        Dim Relay = TryCast(Source, IRaiseItemChangedEvents)
        Dim ObserveItems = _Refresh IsNot Nothing AndAlso Not (TypeOf Source Is IBindingList AndAlso
            Not TypeOf Source Is INotifyCollectionChanged AndAlso Relay IsNot Nothing AndAlso Relay.RaisesItemChangedEvents)
        If Source IsNot Nothing Then
            For Each Item As Object In Source
                Dim Values = _Values(Item)
                If Values Is Nothing Then Throw New InvalidOperationException("The item selector must return an array.")
                For Each Value In Values
                    ChangeTracker.ValidateScalar(Value)
                Next
                Rows.Add(Array.AsReadOnly(DirectCast(Values.Clone(), Object())))
                If ObserveItems AndAlso TypeOf Item Is INotifyPropertyChanged Then Items.Add(DirectCast(Item, INotifyPropertyChanged))
            Next
        End If
        If _Refresh IsNot Nothing Then
            If Not ReferenceEquals(_Observed, Source) Then
                DetachSource()
                _Observed = Source
                If TypeOf Source Is INotifyCollectionChanged Then
                    AddHandler DirectCast(Source, INotifyCollectionChanged).CollectionChanged, AddressOf OnChanged
                ElseIf TypeOf Source Is IBindingList Then
                    AddHandler DirectCast(Source, IBindingList).ListChanged, AddressOf OnChanged
                End If
            End If
            For Each Item In _Items
                If Not Items.Contains(Item) Then RemoveHandler Item.PropertyChanged, AddressOf OnChanged
            Next
            For Each Item In Items
                If Not _Items.Contains(Item) Then AddHandler Item.PropertyChanged, AddressOf OnChanged
            Next
            _Items = Items
        End If
        Return New CollectionSnapshot(Rows)
    End Function

    Private Sub OnChanged(Sender As Object, E As EventArgs)
        _Refresh()
    End Sub

    Private Sub DetachSource()
        If TypeOf _Observed Is INotifyCollectionChanged Then
            RemoveHandler DirectCast(_Observed, INotifyCollectionChanged).CollectionChanged, AddressOf OnChanged
        ElseIf TypeOf _Observed Is IBindingList Then
            RemoveHandler DirectCast(_Observed, IBindingList).ListChanged, AddressOf OnChanged
        End If
        _Observed = Nothing
    End Sub

    Friend Sub Detach()
        DetachSource()
        For Each Item In _Items
            RemoveHandler Item.PropertyChanged, AddressOf OnChanged
        Next
        _Items.Clear()
    End Sub

    ' Distinct instances may compare equal or change their hash code while being edited.
    Private NotInheritable Class ReferenceComparer
        Implements IEqualityComparer(Of INotifyPropertyChanged)

        Private Function Same(X As INotifyPropertyChanged, Y As INotifyPropertyChanged) As Boolean Implements IEqualityComparer(Of INotifyPropertyChanged).Equals
            Return ReferenceEquals(X, Y)
        End Function

        Private Function Identity(Item As INotifyPropertyChanged) As Integer Implements IEqualityComparer(Of INotifyPropertyChanged).GetHashCode
            Return RuntimeHelpers.GetHashCode(Item)
        End Function
    End Class
End Class
