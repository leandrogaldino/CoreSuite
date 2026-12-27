Imports System.ComponentModel

Public Partial Class RecordNavigator
    Public Sub MoveToFirst()
        Move(NavigationDirection.First)
    End Sub

    Public Function MoveToFirstAsync() As Task
        Return MoveAsync(NavigationDirection.First)
    End Function

    Public Sub MoveToPrevious()
        Move(NavigationDirection.Previous)
    End Sub

    Public Function MoveToPreviousAsync() As Task
        Return MoveAsync(NavigationDirection.Previous)
    End Function

    Public Sub MoveToNext()
        Move(NavigationDirection.[Next])
    End Sub

    Public Function MoveToNextAsync() As Task
        Return MoveAsync(NavigationDirection.[Next])
    End Function

    Public Sub MoveToLast()
        Move(NavigationDirection.Last)
    End Sub

    Public Function MoveToLastAsync() As Task
        Return MoveAsync(NavigationDirection.Last)
    End Function

    ''' <summary>Captures the destination before callbacks and returns a function to select it if still valid.</summary>
    Protected MustOverride Function PrepareMove(TargetPosition As Integer) As Func(Of Boolean)

    Private Function GetMove(Direction As NavigationDirection) As Func(Of Boolean)
        If IsDisposed OrElse IsNavigating Then Return Nothing
        RefreshButtons()
        Select Case Direction
            Case NavigationDirection.First
                If CanMoveFirst Then Return PrepareMove(1)
            Case NavigationDirection.Previous
                If CanMovePrevious Then Return PrepareMove(Position - 1)
            Case NavigationDirection.[Next]
                If CanMoveNext Then Return PrepareMove(Position + 1)
            Case NavigationDirection.Last
                If CanMoveLast Then Return PrepareMove(Count)
        End Select
        Return Nothing
    End Function

    Private Function BeginMove() As CancelEventArgs
        _IsNavigating = True
        UpdateButtonStates()
        Dim Args As New CancelEventArgs()
        ActionBeforeMove?.Invoke(Args)
        Return Args
    End Function

    Private Function ApplyMove(Args As CancelEventArgs, Apply As Func(Of Boolean)) As Boolean
        If Args.Cancel OrElse IsDisposed Then Return False
        If Not Apply() OrElse IsDisposed Then Return False
        ActionAfterMove?.Invoke()
        Return True
    End Function

    Private Sub Move(Direction As NavigationDirection)
        EnsureSynchronousNavigation()
        Dim Apply = GetMove(Direction)
        If Apply Is Nothing Then Return
        Try
            ApplyMove(BeginMove(), Apply)
        Finally
            FinishMove()
        End Try
    End Sub

    Private Async Function MoveAsync(Direction As NavigationDirection) As Task
        If ActionBeforeMoveAsync Is Nothing AndAlso ActionAfterMoveAsync Is Nothing Then
            If Not IsDisposed Then Move(Direction)
            Return
        End If
        Dim Apply = GetMove(Direction)
        If Apply Is Nothing Then Return
        Try
            Dim Args = BeginMove()
            If Args.Cancel OrElse IsDisposed Then Return
            If ActionBeforeMoveAsync IsNot Nothing Then Await ActionBeforeMoveAsync.Invoke(Args)
            If Not ApplyMove(Args, Apply) Then Return
            If Not IsDisposed AndAlso ActionAfterMoveAsync IsNot Nothing Then Await ActionAfterMoveAsync.Invoke()
        Finally
            FinishMove()
        End Try
    End Function

    Private Sub FinishMove()
        _IsNavigating = False
        If IsDisposed Then Return
        RefreshButtons()
        OnNavigationFinished()
    End Sub

    Protected Overridable Sub OnNavigationFinished()
    End Sub

    Private Sub EnsureSynchronousNavigation()
        ThrowIfDisposed()
        If ActionBeforeMoveAsync IsNot Nothing OrElse ActionAfterMoveAsync IsNot Nothing Then
            Throw New InvalidOperationException("Synchronous navigation cannot be used while asynchronous callbacks are configured. Use the corresponding asynchronous method.")
        End If
    End Sub
End Class
