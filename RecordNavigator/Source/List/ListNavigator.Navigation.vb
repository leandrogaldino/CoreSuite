Public Partial Class ListNavigator(Of T)
    Private Function GetKey(Item As T) As Object
        If _KeySelector Is Nothing Then Return Item
        Return _KeySelector(Item)
    End Function

    Private Function ResolveIndex(Items As IReadOnlyList(Of T), Index As Integer, Key As Object) As Integer
        If Items Is Nothing OrElse Index < 0 Then Return -1
        If Index < Items.Count AndAlso Object.Equals(GetKey(Items(Index)), Key) Then Return Index
        If _KeySelector Is Nothing AndAlso Not UsesGrid Then Return -1
        Return FindKey(Items, Key)
    End Function

    Private Function FindKey(Items As IReadOnlyList(Of T), Key As Object) As Integer
        If Items Is Nothing OrElse Key Is Nothing Then Return -1
        For Candidate As Integer = 0 To Items.Count - 1
            If Object.Equals(GetKey(Items(Candidate)), Key) Then Return Candidate
        Next
        Return -1
    End Function

    Protected Overrides Function PrepareMove(TargetPosition As Integer) As Func(Of Boolean)
        Dim Provider = _ItemsProvider
        Dim Selector = _KeySelector
        Dim Grid = _Grid
        Dim RowSelector = _RowKeySelector
        Dim Source = Grid?.DataSource
        Dim Binding = TryCast(Source, System.Windows.Forms.BindingSource)
        Dim BoundSource = Binding?.DataSource
        Dim BoundMember = Binding?.DataMember
        Dim Items = GetItems()
        If Items Is Nothing OrElse TargetPosition < 1 OrElse TargetPosition > Items.Count Then Return Nothing
        Dim TargetIndex = TargetPosition - 1
        Dim TargetKey = GetKey(Items(TargetIndex))
        Dim OriginIndex = _CurrentIndex
        Dim OriginKey = _CurrentKey

        Return Function()
                   If Not ReferenceEquals(Provider, _ItemsProvider) OrElse Not ReferenceEquals(Selector, _KeySelector) Then Return False
                   If Not ReferenceEquals(Grid, _Grid) OrElse Not ReferenceEquals(RowSelector, _RowKeySelector) OrElse
                      Not ReferenceEquals(Source, Grid?.DataSource) Then Return False
                   If Binding IsNot Nothing AndAlso (Not ReferenceEquals(BoundSource, Binding.DataSource) OrElse
                      BoundMember <> Binding.DataMember) Then Return False
                   ' A confirmation may replace all items, even when the grid rows did not change.
                   _VisibleItems = Nothing
                   Dim Updated = GetItems()
                   If (OriginIndex < 0) <> (_CurrentIndex < 0) OrElse Not Object.Equals(OriginKey, _CurrentKey) Then Return False
                   If Not UsesGrid AndAlso OriginIndex >= 0 AndAlso ResolveIndex(Updated, OriginIndex, OriginKey) < 0 Then Return False
                   Dim Destination = ResolveIndex(Updated, TargetIndex, TargetKey)
                   If Destination < 0 Then Return False
                   _CurrentIndex = Destination
                   _CurrentKey = TargetKey
                   RefreshButtons()
                   Return True
               End Function
    End Function
End Class
