Imports System.Windows.Forms

Public Partial Class RecordNavigator

    ''' <summary>
    ''' Reports exceptions raised by a ToolStrip navigation click.
    ''' Explicit calls to MoveToXxxAsync continue to propagate exceptions via Task.
    ''' </summary>
    Public Event NavigationFailed As EventHandler(Of NavigationErrorEventArgs)

    Private Async Sub FirstButton_Click(sender As Object, e As EventArgs)
        Try
            Await MoveToFirstAsync()
        Catch ex As Exception
            ReportNavigationFailure(NavigationDirection.First, ex)
        End Try
    End Sub

    Private Async Sub PreviousButton_Click(sender As Object, e As EventArgs)
        Try
            Await MoveToPreviousAsync()
        Catch ex As Exception
            ReportNavigationFailure(NavigationDirection.Previous, ex)
        End Try
    End Sub

    Private Async Sub NextButton_Click(sender As Object, e As EventArgs)
        Try
            Await MoveToNextAsync()
        Catch ex As Exception
            ReportNavigationFailure(NavigationDirection.[Next], ex)
        End Try
    End Sub

    Private Async Sub LastButton_Click(sender As Object, e As EventArgs)
        Try
            Await MoveToLastAsync()
        Catch ex As Exception
            ReportNavigationFailure(NavigationDirection.Last, ex)
        End Try
    End Sub

    Private Sub ReportNavigationFailure(Direction As NavigationDirection, ex As Exception)
        ' A click must not surface an unhandled exception through Async Sub.
        Try
            Trace.TraceError("RecordNavigator: navigation {0} failed: {1}", Direction, ex)
        Catch
            ' Trace listeners are external; reporting failures must not escape Async Sub.
        End Try
        Try
            RaiseEvent NavigationFailed(Me, New NavigationErrorEventArgs(Direction, ex))
        Catch notificationError As Exception
            ' Client event handlers must not crash the WinForms synchronization context.
            Try
                Trace.TraceError("RecordNavigator: NavigationFailed handler failed: {0}", notificationError)
            Catch
                ' Diagnostics are best-effort; the original callback error was handled.
            End Try
        End Try
    End Sub
End Class
