Imports System.Threading
Partial Public Class LookupBox
    Private Sub ScheduleSearch()
        _SearchTimer.Stop()
        If _IsDisposing OrElse IsInDesignMode() OrElse _SuppressTextChanged OrElse Not SearchEnabled OrElse Not Enabled OrElse Me.ReadOnly Then Return
        If HasSelection Then Return
        'Cancel immediately on every edit, not only when the next debounced request begins.
        CancelActiveSearch()
        _Results = Array.Empty(Of Object)()
        If TextLength = 0 OrElse Not Focused Then
            CloseDropDown()
            Return
        End If
        If TextLength < MinimumCharacters Then
            Dim RemainingCharacters As Integer = MinimumCharacters - TextLength
            ShowDropDownStatus(FormatCharactersRemainingMessage(RemainingCharacters))
            Return
        End If
        If IsDropDownOpen AndAlso Not _DropDown.ShowingResults Then ShowDropDownStatus(LookupBox.Localization.LoadingText)
        _SearchTimer.Start()
    End Sub
    Private Function CanSearchCurrentText() As Boolean
        Return SearchEnabled AndAlso Enabled AndAlso Not Me.ReadOnly AndAlso TextLength >= MinimumCharacters
    End Function
    Private Async Sub SearchTimerTick(Sender As Object, E As EventArgs)
        _SearchTimer.Stop()
        Await PerformSearchAsync()
    End Sub
    Private Async Sub StartSearch()
        _SearchTimer.Stop()
        Await PerformSearchAsync()
    End Sub
    Private Async Function PerformSearchAsync() As Task(Of IReadOnlyList(Of Object))
        If Not CanSearchCurrentText() OrElse _IsDisposing OrElse IsInDesignMode() Then Return Array.Empty(Of Object)()
        CancelActiveSearch()
        _SearchVersion += 1
        Dim RequestVersion As Long = _SearchVersion
        Dim RequestCancellation As New CancellationTokenSource()
        _SearchCancellation = RequestCancellation
        Dim SearchText As String = Text
        Dim Stopwatch As Stopwatch = Stopwatch.StartNew()
        SetIsSearching(True)
        If Not IsDropDownOpen OrElse Not _DropDown.ShowingResults Then ShowDropDownStatus(LookupBox.Localization.LoadingText)
        Try
            Dim Args As New LookupSearchRequestedEventArgs(SearchText, RequestCancellation.Token)
            RaiseEvent SearchRequested(Me, Args)
            If Args.Cancel Then
                If _Results.Count > 0 Then
                    ShowDropDownResults(_Results)
                Else
                    CloseDropDown()
                End If
                Return _Results
            End If
            If Not Args.HasSearchOperation Then Throw New InvalidOperationException(LookupBox.Localization.SearchNotConfiguredText)
            Dim SearchResults As IReadOnlyList(Of Object) = Await Args.GetResultsAsync()
            If RequestCancellation.IsCancellationRequested OrElse RequestVersion <> _SearchVersion Then Return Array.Empty(Of Object)()
            Dim NonNullResults As List(Of Object) = If(SearchResults, Array.Empty(Of Object)()).Where(Function(Item) Item IsNot Nothing).ToList()
            Dim WasTruncated As Boolean = MaximumResults > 0 AndAlso NonNullResults.Count > MaximumResults
            If WasTruncated Then NonNullResults = NonNullResults.Take(MaximumResults).ToList()
            _Results = NonNullResults
            Stopwatch.Stop()
            If AutoSelectSingleResult AndAlso _Results.Count = 1 Then
                SelectItemCore(_Results(0))
            ElseIf _Results.Count = 0 Then
                ShowDropDownStatus(LookupBox.Localization.NoResultsText)
            Else
                ShowDropDownResults(_Results)
            End If
            RaiseEvent SearchCompleted(Me, New LookupSearchCompletedEventArgs(SearchText, _Results, Stopwatch.Elapsed, WasTruncated))
            Return _Results
        Catch Canceled As OperationCanceledException When RequestCancellation.IsCancellationRequested OrElse RequestVersion <> _SearchVersion
            Return Array.Empty(Of Object)()
        Catch Failure As Exception
            If RequestCancellation.IsCancellationRequested OrElse RequestVersion <> _SearchVersion Then Return Array.Empty(Of Object)()
            Stopwatch.Stop()
            _Results = Array.Empty(Of Object)()
            ShowDropDownStatus(LookupBox.Localization.SearchErrorText)
            RaiseEvent SearchFailed(Me, New LookupSearchFailedEventArgs(SearchText, Failure))
            Return _Results
        Finally
            If RequestVersion = _SearchVersion Then
                If ReferenceEquals(_SearchCancellation, RequestCancellation) Then _SearchCancellation = Nothing
                SetIsSearching(False)
            End If
            RequestCancellation.Dispose()
        End Try
    End Function
    Private Sub CancelActiveSearch()
        _SearchTimer.Stop()
        _SearchVersion += 1
        Dim Cancellation As CancellationTokenSource = _SearchCancellation
        _SearchCancellation = Nothing
        If Cancellation IsNot Nothing AndAlso Not Cancellation.IsCancellationRequested Then Cancellation.Cancel()
        SetIsSearching(False)
    End Sub
    Private Sub SetIsSearching(Value As Boolean)
        If _IsSearching = Value Then Return
        _IsSearching = Value
        If _ActionButton IsNot Nothing Then _ActionButton.IsSearching = Value
        UpdateActionButtonLayout()
        RaiseEvent IsSearchingChanged(Me, EventArgs.Empty)
    End Sub
    Private Function FormatCharactersRemainingMessage(RemainingCharacters As Integer) As String
        Try
            Return String.Format(LookupBox.Localization.CharactersRemainingText, RemainingCharacters)
        Catch InvalidFormat As FormatException
            Return LookupBox.Localization.CharactersRemainingText
        End Try
    End Function
End Class
