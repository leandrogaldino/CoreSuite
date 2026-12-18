Imports System.Net
Imports System.Net.Http
Imports System.Threading
''' <summary>
''' Provides internet connectivity monitoring, periodically checking access to known
''' endpoints and raising events when the connectivity status changes.
''' </summary>
Public Class Connectivity
    Implements IDisposable
    Private _LastStatus As Boolean
    Private ReadOnly _SyncRoot As New Object()
    Private ReadOnly _CheckLock As New SemaphoreSlim(1, 1)
    Private _Monitor As Task
    Public Property OfflineInterval As TimeSpan?
    Public Property CheckTimeout As TimeSpan = TimeSpan.FromSeconds(5)
    Public Event CheckCompleted(sender As Object, e As ConnectivityEventArgs)
    Public Event CheckStarted As EventHandler
    Private _Cancellation As CancellationTokenSource
    Private _HasStatus As Boolean
    Private Shared ReadOnly _Client As New HttpClient() With {.Timeout = TimeSpan.FromSeconds(3)}
    Private Shared ReadOnly _Addresses As String() = {
        "https://www.google.com/",
        "https://www.microsoft.com/",
        "https://www.facebook.com/",
        "https://aws.amazon.com/",
        "https://www.cloudflare.com/",
        "https://github.com/",
        "https://www.youtube.com/"
    }
    ''' <summary>
    ''' Occurs when the connectivity status changes (connected or disconnected).
    ''' </summary>
    Public Event ConnectivityChanged(sender As Object, e As ConnectivityEventArgs)
    ''' <summary>
    ''' Occurs when an internet connection is established.
    ''' </summary>
    Public Event Connected(sender As Object, e As EventArgs)
    ''' <summary>
    ''' Occurs when the internet connection is lost.
    ''' </summary>
    Public Event Disconnected(sender As Object, e As EventArgs)
    ''' <summary>
    ''' Gets or sets the time interval between connectivity checks while monitoring is active.
    ''' </summary>
    Public Property MonitoringInterval As TimeSpan = TimeSpan.FromSeconds(1)
    ''' <summary>
    ''' Gets a value indicating whether connectivity monitoring is currently running.
    ''' </summary>
    Public ReadOnly Property IsMonitoring As Boolean
        Get
            SyncLock _SyncRoot
                Return _Cancellation IsNot Nothing
            End SyncLock
        End Get
    End Property
    ''' <summary>
    ''' Gets a value indicating whether an internet connection is available, based on the last check performed.
    ''' </summary>
    Public ReadOnly Property IsConnected As Boolean
        Get
            SyncLock _SyncRoot
                Return _HasStatus AndAlso _LastStatus
            End SyncLock
        End Get
    End Property
    ''' <summary>
    ''' Starts continuous background monitoring of internet connectivity.
    ''' </summary>
    Public Sub StartMonitoring()
        SyncLock _SyncRoot
            If _Cancellation IsNot Nothing Then Return
            _HasStatus = False
            Dim Source As New CancellationTokenSource()
            _Cancellation = Source
            _Monitor = Task.Run(Function() MonitorConnectivity(Source))
        End SyncLock
    End Sub

    Private Async Function MonitorConnectivity(Source As CancellationTokenSource) As Task
        Dim Token = Source.Token
        Try
            While Not Token.IsCancellationRequested
                Try
                    Await CheckAsync(Token).ConfigureAwait(False)
                Catch ex As OperationCanceledException When Token.IsCancellationRequested
                    Exit While
                Catch ex As Exception
                    Diagnostics.Trace.TraceError(ex.Message)
                End Try
                Dim Interval = If(IsConnected, MonitoringInterval, OfflineInterval.GetValueOrDefault(MonitoringInterval))
                If Interval <= TimeSpan.Zero OrElse Interval.TotalMilliseconds > Integer.MaxValue Then Interval = TimeSpan.FromSeconds(1)
                Await Task.Delay(Interval, Token).ConfigureAwait(False)
            End While
        Catch ex As OperationCanceledException When Token.IsCancellationRequested
        Finally
            SyncLock _SyncRoot
                If _Cancellation Is Source Then _Cancellation = Nothing
                Source.Dispose()
            End SyncLock
        End Try
    End Function

    Public Sub StopMonitoring()
        SyncLock _SyncRoot
            Dim Source = _Cancellation
            _Cancellation = Nothing
            Source?.Cancel()
        End SyncLock
    End Sub

    Public Function CheckNowAsync() As Task
        SyncLock _SyncRoot
            If _Cancellation Is Nothing Then Return Task.CompletedTask
            Return CheckAsync(_Cancellation.Token)
        End SyncLock
    End Function

    Private Async Function CheckAsync(Token As CancellationToken) As Task
        Await _CheckLock.WaitAsync(Token).ConfigureAwait(False)
        Try
            RaiseEvent CheckStarted(Me, EventArgs.Empty)
            Dim Available = Await ProbeAsync(Token).ConfigureAwait(False)
            Dim Changed As Boolean
            SyncLock _SyncRoot
                Token.ThrowIfCancellationRequested()
                Changed = Not _HasStatus OrElse Available <> _LastStatus
                _HasStatus = True
                _LastStatus = Available
            End SyncLock
            If Changed Then CheckStatusChange(Available)
            RaiseEvent CheckCompleted(Me, New ConnectivityEventArgs(Available))
        Finally
            _CheckLock.Release()
        End Try
    End Function

    Private Sub CheckStatusChange(CurrentStatus As Boolean)
        Dim Args As New ConnectivityEventArgs(CurrentStatus)
        RaiseEvent ConnectivityChanged(Me, Args)
        If CurrentStatus Then
            RaiseEvent Connected(Me, EventArgs.Empty)
        Else
            RaiseEvent Disconnected(Me, EventArgs.Empty)
        End If
    End Sub
    ''' <summary>
    ''' Asynchronously checks whether an internet connection is available by
    ''' testing access to a list of known endpoints.
    ''' </summary>
    ''' <returns>A task that returns <c>True</c> if any endpoint responds successfully; otherwise, <c>False</c>.</returns>
    Public Function IsAvailableAsync() As Task(Of Boolean)
        SyncLock _SyncRoot
            Return ProbeAsync(If(_Cancellation?.Token, CancellationToken.None))
        End SyncLock
    End Function

    Private Async Function ProbeAsync(Caller As CancellationToken) As Task(Of Boolean)
        Using Cycle = CancellationTokenSource.CreateLinkedTokenSource(Caller)
            Cycle.CancelAfter(CheckTimeout)
            Try
                Return Await ProbeAddressesAsync(Cycle.Token).ConfigureAwait(False)
            Catch ex As OperationCanceledException When Not Caller.IsCancellationRequested
                Return False
            End Try
        End Using
    End Function

    Private Async Function ProbeAddressesAsync(Token As CancellationToken) As Task(Of Boolean)
        For Each Address In _Addresses
            Try
                Using Request As New HttpRequestMessage(HttpMethod.Head, Address)
                    Using Response = Await _Client.SendAsync(Request, HttpCompletionOption.ResponseHeadersRead, Token).ConfigureAwait(False)
                        If Response.IsSuccessStatusCode Then Return True
                        If Response.StatusCode = HttpStatusCode.MethodNotAllowed Then
                            Using GetResponse = Await _Client.GetAsync(Address, HttpCompletionOption.ResponseHeadersRead, Token).ConfigureAwait(False)
                                If GetResponse.IsSuccessStatusCode Then Return True
                            End Using
                        End If
                    End Using
                End Using
            Catch ex As OperationCanceledException
                If Token.IsCancellationRequested Then Throw
            Catch ex As HttpRequestException
            End Try
        Next
        Return False
    End Function
    ''' <summary>
    ''' Synchronously checks whether an internet connection is available.
    ''' </summary>
    ''' <returns><c>True</c> if the internet is available; otherwise, <c>False</c>.</returns>
    Public Function IsAvailable() As Boolean
        Return IsAvailableAsync().GetAwaiter().GetResult()
    End Function
    ''' <summary>
    ''' Releases the resources used by this instance, stopping any ongoing monitoring.
    ''' </summary>
    Public Sub Dispose() Implements IDisposable.Dispose
        StopMonitoring()
        GC.SuppressFinalize(Me)
    End Sub
End Class
''' <summary>
''' Provides data for events related to changes in connectivity status.
''' </summary>
Public Class ConnectivityEventArgs
    Inherits EventArgs
    ''' <summary>
    ''' Gets a value indicating whether an internet connection is available.
    ''' </summary>
    Public ReadOnly Property InternetAvailable As Boolean
    ''' <summary>
    ''' Initializes a new instance of the <see cref="ConnectivityEventArgs"/> class.
    ''' </summary>
    ''' <param name="InternetAvailable">Indicates whether the internet was available at the time of the event.</param>
    Public Sub New(InternetAvailable As Boolean)
        Me.InternetAvailable = InternetAvailable
    End Sub
End Class
