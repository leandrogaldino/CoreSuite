Public Partial Class ListNavigator(Of T)
    Private Function GetKey(Item As T) As Object
        If _KeySelector Is Nothing Then Return Item
        Return _KeySelector(Item)
    End Function

    Private Function ResolveIndex(Items As IReadOnlyList(Of T), Index As Integer, Key As Object) As Integer
        If Items Is Nothing OrElse Index < 0 Then Return -1
        If Index < Items.Count AndAlso Object.Equals(GetKey(Items(Index)), Key) Then Return Index
        If _KeySelector Is Nothing Then Return -1
        For Candidate As Integer = 0 To Items.Count - 1
            If Object.Equals(GetKey(Items(Candidate)), Key) Then Return Candidate
        Next
        Return -1
    End Function

    Protected Overrides Function PrepareMove(TargetPosition As Integer) As Func(Of Boolean)
        Dim Provider = _ItemsProvider
        Dim Selector = _KeySelector
        Dim Items = Provider?.Invoke()
        If Items Is Nothing OrElse TargetPosition < 1 OrElse TargetPosition > Items.Count Then Return Nothing
        Dim TargetIndex = TargetPosition - 1
        Dim TargetKey = GetKey(Items(TargetIndex))
        Dim OriginIndex = _CurrentIndex
        Dim OriginKey = _CurrentKey

        Return Function()
                   If Not ReferenceEquals(Provider, _ItemsProvider) OrElse Not ReferenceEquals(Selector, _KeySelector) Then Return False
                   Dim Updated = Provider()
                   If (OriginIndex < 0) <> (_CurrentIndex < 0) OrElse Not Object.Equals(OriginKey, _CurrentKey) Then Return False
                   If OriginIndex >= 0 AndAlso ResolveIndex(Updated, OriginIndex, OriginKey) < 0 Then Return False
                   Dim Destination = ResolveIndex(Updated, TargetIndex, TargetKey)
                   If Destination < 0 Then Return False
                   SelectIndex(Destination)
                   Return True
               End Function
    End Function
End Class
