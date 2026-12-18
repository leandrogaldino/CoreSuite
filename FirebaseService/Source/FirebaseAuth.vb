Imports CoreSuite.Helpers
Imports System.Net.Http
Imports System.Text
Imports Newtonsoft.Json
Imports System.Threading
''' <summary>
''' Authenticates Firebase users with email and password and manages their in-memory session.
''' </summary>
Public NotInheritable Class FirebaseAuth
    Private Shared ReadOnly RefreshThreshold As TimeSpan = TimeSpan.FromMinutes(1)
    Private ReadOnly _Client As FirebaseClient
    Private ReadOnly _AuthenticationLock As New SemaphoreSlim(1, 1)
    Private ReadOnly _SessionLock As New Object()
    Private _RefreshToken As String = String.Empty
    Private _TokenExpirationUtc As DateTime = DateTime.MinValue
    Private _UserId As String
    Private _Email As String
    Private _SessionVersion As Long
    Private _AutoLoginCredentials As System.Net.NetworkCredential
    Friend Sub New(Client As FirebaseClient)
        _Client = Client
    End Sub
    ''' <summary>
    ''' Gets a value indicating whether a non-expired Firebase ID token is currently stored.
    ''' </summary>
    Public ReadOnly Property IsLoggedIn As Boolean
        Get
            SyncLock _SessionLock
                Return Not String.IsNullOrWhiteSpace(_Client.Token) AndAlso _TokenExpirationUtc > DateTime.UtcNow
            End SyncLock
        End Get
    End Property
    ''' <summary>
    ''' Gets a value indicating whether the current session has a refresh token.
    ''' </summary>
    Public ReadOnly Property CanRefreshSession As Boolean
        Get
            SyncLock _SessionLock
                Return Not String.IsNullOrWhiteSpace(_RefreshToken)
            End SyncLock
        End Get
    End Property
    ''' <summary>
    ''' Gets the Firebase user identifier returned by the latest successful sign-in or refresh operation.
    ''' </summary>
    Public ReadOnly Property UserId As String
        Get
            SyncLock _SessionLock
                Return _UserId
            End SyncLock
        End Get
    End Property
    ''' <summary>
    ''' Gets the email address returned by the latest successful sign-in operation.
    ''' </summary>
    Public ReadOnly Property Email As String
        Get
            SyncLock _SessionLock
                Return _Email
            End SyncLock
        End Get
    End Property
    ''' <summary>
    ''' Gets the UTC expiration time of the current Firebase ID token.
    ''' </summary>
    Public ReadOnly Property TokenExpirationUtc As DateTime
        Get
            SyncLock _SessionLock
                Return _TokenExpirationUtc
            End SyncLock
        End Get
    End Property
    ''' <summary>
    ''' Configures sign-in on the next authenticated request without contacting Firebase.
    ''' </summary>
    Public Sub ConfigureAutoLogin(Email As String, Password As String)
        ValidateCredentials(Email, Password)
        SyncLock _SessionLock
            ClearSession()
            _AutoLoginCredentials = New System.Net.NetworkCredential(Email, Password)
        End SyncLock
    End Sub
    ''' <summary>
    ''' Indicates whether automatic sign-in is configured, independently of the current token.
    ''' </summary>
    Public ReadOnly Property IsAutoLoginConfigured As Boolean
        Get
            SyncLock _SessionLock
                Return _AutoLoginCredentials IsNot Nothing
            End SyncLock
        End Get
    End Property
    ''' <summary>
    ''' Authenticates an existing Firebase user and disables automatic sign-in on success.
    ''' </summary>
    ''' <param name="Email">The user's email address.</param>
    ''' <param name="Password">The user's password.</param>
    ''' <param name="CancellationToken">A token that can cancel the operation.</param>
    ''' <exception cref="ArgumentException">The email address or password is empty.</exception>
    ''' <exception cref="FirebaseException">Firebase rejects the credentials, returns an invalid response or cannot be reached.</exception>
    Public Async Function LoginAsync(Email As String, Password As String, Optional CancellationToken As CancellationToken = Nothing) As Task
        ValidateCredentials(Email, Password)
        Await _AuthenticationLock.WaitAsync(CancellationToken).ConfigureAwait(False)
        Try
            Dim Version As Long
            SyncLock _SessionLock
                Version = _SessionVersion
            End SyncLock
            Await LoginCoreAsync(Email, Password, Version, False, CancellationToken).ConfigureAwait(False)
        Finally
            _AuthenticationLock.Release()
        End Try
    End Function
    Private Shared Sub ValidateCredentials(Email As String, Password As String)
        If String.IsNullOrWhiteSpace(Email) Then Throw New ArgumentException("The email address cannot be empty.", NameOf(Email))
        If String.IsNullOrEmpty(Password) Then Throw New ArgumentException("The password cannot be empty.", NameOf(Password))
    End Sub
    Private Async Function LoginCoreAsync(Email As String, Password As String, Version As Long, Automatic As Boolean, CancellationToken As CancellationToken) As Task
        Dim Url As String = $"https://identitytoolkit.googleapis.com/v1/accounts:signInWithPassword?key={Uri.EscapeDataString(_Client.Options.ApiKey)}"
        Dim Payload As New Dictionary(Of String, Object) From {{"email", Email}, {"password", Password}, {"returnSecureToken", True}}
        Dim JsonBody As String = FirebaseClient.SerializeJson(Payload)
        Using OperationSource As CancellationTokenSource = _Client.CreateOperationCancellationSource(False, CancellationToken)
            Try
                Using Request As HttpRequestMessage = _Client.CreateRequest(HttpMethod.Post, Url)
                    Request.Content = New StringContent(JsonBody, Encoding.UTF8, "application/json")
                    Using Response As HttpResponseMessage = Await _Client.SendAsync(Request, FirebaseServiceArea.Authentication, HttpCompletionOption.ResponseContentRead, OperationSource.Token).ConfigureAwait(False)
                        Await FirebaseClient.EnsureSuccessAsync(Response, FirebaseServiceArea.Authentication, OperationSource.Token).ConfigureAwait(False)
                        Dim ResponseBody As String = Await HttpHelper.ReadAsStringAsync(Response.Content, OperationSource.Token).ConfigureAwait(False)
                        Dim LoginResponse As FirebaseSignInResponse
                        Try
                            LoginResponse = FirebaseClient.DeserializeJson(Of FirebaseSignInResponse)(ResponseBody)
                        Catch ex As JsonException
                            Throw FirebaseException.CreateInvalidResponse(FirebaseServiceArea.Authentication, "Firebase Authentication returned malformed JSON.", ex)
                        End Try
                        ValidateSessionResponse(LoginResponse?.IdToken, LoginResponse?.RefreshToken, LoginResponse?.ExpiresIn)
                        ApplySession(LoginResponse.IdToken, LoginResponse.RefreshToken, LoginResponse.ExpiresIn, LoginResponse.LocalId, LoginResponse.Email, Version, Automatic)
                    End Using
                End Using
            Catch ex As OperationCanceledException When Not CancellationToken.IsCancellationRequested
                Throw FirebaseException.CreateTimeout(FirebaseServiceArea.Authentication, ex)
            End Try
        End Using
    End Function
    ''' <summary>
    ''' Immediately exchanges the stored refresh token for a new Firebase ID token.
    ''' </summary>
    ''' <param name="CancellationToken">A token that can cancel the operation.</param>
    ''' <returns><see langword="True"/> when the session was refreshed; <see langword="False"/> when no refresh token is stored.</returns>
    ''' <exception cref="FirebaseException">Firebase rejects the refresh token, returns an invalid response or cannot be reached.</exception>
    Public Function RefreshSessionAsync(Optional CancellationToken As CancellationToken = Nothing) As Task(Of Boolean)
        Return RefreshSessionCoreAsync(True, False, CancellationToken)
    End Function
    ''' <summary>
    ''' Ensures a valid ID token by refreshing it or signing in automatically when configured.
    ''' </summary>
    ''' <param name="CancellationToken">A token that can cancel the operation.</param>
    ''' <exception cref="FirebaseException">No refreshable session exists or the refresh operation fails.</exception>
    Public Async Function EnsureValidTokenAsync(Optional CancellationToken As CancellationToken = Nothing) As Task
        If Not TokenNeedsRefresh() Then Return
        If Not Await RefreshSessionCoreAsync(False, True, CancellationToken).ConfigureAwait(False) Then Throw FirebaseException.CreateAuthenticationRequired()
    End Function
    ''' <summary>
    ''' Contacts Firebase Authentication even when the cached ID token is still valid.
    ''' Reports the outcome without accessing Firestore or Storage.
    ''' </summary>
    Public Async Function VerifyAuthenticationAsync(Optional CancellationToken As CancellationToken = Nothing) As Task
        Try
            If Not Await RefreshSessionCoreAsync(True, True, CancellationToken).ConfigureAwait(False) Then Throw FirebaseException.CreateAuthenticationRequired()
            _Client.Report(FirebaseCommunicationStatus.Connected)
        Catch ex As FirebaseException
            Select Case ex.ErrorCode
                Case "AUTHENTICATION_REQUIRED"
                    _Client.Report(FirebaseCommunicationStatus.AuthenticationFailed)
                Case "INVALID_RESPONSE"
                    _Client.Report(FirebaseCommunicationStatus.Unavailable)
            End Select
            Throw
        End Try
    End Function
    ''' <summary>
    ''' Clears the session and automatic sign-in credentials.
    ''' </summary>
    Public Sub Logout()
        SyncLock _SessionLock
            ClearSession()
        End SyncLock
    End Sub
    Private Sub ClearSession()
        _SessionVersion += 1
        _Client.Token = Nothing
        _RefreshToken = String.Empty
        _TokenExpirationUtc = DateTime.MinValue
        _UserId = Nothing
        _Email = Nothing
        _AutoLoginCredentials = Nothing
    End Sub
    Private Async Function RefreshSessionCoreAsync(ForceRefresh As Boolean, AllowAutoLogin As Boolean, CancellationToken As CancellationToken) As Task(Of Boolean)
        Await _AuthenticationLock.WaitAsync(CancellationToken).ConfigureAwait(False)
        Try
            If Not ForceRefresh AndAlso Not TokenNeedsRefresh() Then Return True
            Dim CurrentRefreshToken As String
            Dim CurrentSessionVersion As Long
            Dim Credentials As System.Net.NetworkCredential
            SyncLock _SessionLock
                Credentials = _AutoLoginCredentials
                CurrentRefreshToken = _RefreshToken
                CurrentSessionVersion = _SessionVersion
            End SyncLock
            If Not String.IsNullOrWhiteSpace(CurrentRefreshToken) Then
                Try
                    Return Await ExchangeTokenAsync(CurrentRefreshToken, CurrentSessionVersion, CancellationToken).ConfigureAwait(False)
                Catch ex As FirebaseException When AllowAutoLogin AndAlso Credentials IsNot Nothing AndAlso
                    (ex.ErrorCode = "INVALID_REFRESH_TOKEN" OrElse
                     ex.ErrorCode = "TOKEN_EXPIRED" OrElse
                     (ex.StatusCode = System.Net.HttpStatusCode.Unauthorized AndAlso ex.ErrorCode = "UNAUTHENTICATED"))
                    ' Retry once with the configured credentials after a rejected refresh.
                End Try
            End If
            If Not AllowAutoLogin OrElse Credentials Is Nothing Then Return False
            SyncLock _SessionLock
                If CurrentSessionVersion <> _SessionVersion Then Return False
            End SyncLock
            Await LoginCoreAsync(Credentials.UserName, Credentials.Password, CurrentSessionVersion, True, CancellationToken).ConfigureAwait(False)
            Return True
        Finally
            _AuthenticationLock.Release()
        End Try
    End Function
    Private Async Function ExchangeTokenAsync(CurrentRefreshToken As String, CurrentSessionVersion As Long, CancellationToken As CancellationToken) As Task(Of Boolean)
        Dim Url As String = $"https://securetoken.googleapis.com/v1/token?key={Uri.EscapeDataString(_Client.Options.ApiKey)}"
        Dim Values As New Dictionary(Of String, String) From {{"grant_type", "refresh_token"}, {"refresh_token", CurrentRefreshToken}}
        Using OperationSource As CancellationTokenSource = _Client.CreateOperationCancellationSource(False, CancellationToken)
            Try
                Using Request As HttpRequestMessage = _Client.CreateRequest(HttpMethod.Post, Url)
                    Request.Content = New FormUrlEncodedContent(Values)
                    Using Response As HttpResponseMessage = Await _Client.SendAsync(Request, FirebaseServiceArea.Authentication, HttpCompletionOption.ResponseContentRead, OperationSource.Token).ConfigureAwait(False)
                        Await FirebaseClient.EnsureSuccessAsync(Response, FirebaseServiceArea.Authentication, OperationSource.Token).ConfigureAwait(False)
                        Dim ResponseBody As String = Await HttpHelper.ReadAsStringAsync(Response.Content, OperationSource.Token).ConfigureAwait(False)
                        Dim RefreshResponse As FirebaseRefreshResponse
                        Try
                            RefreshResponse = FirebaseClient.DeserializeJson(Of FirebaseRefreshResponse)(ResponseBody)
                        Catch ex As JsonException
                            Throw FirebaseException.CreateInvalidResponse(FirebaseServiceArea.Authentication, "Firebase Authentication returned malformed refresh JSON.", ex)
                        End Try
                        ValidateSessionResponse(RefreshResponse?.IdToken, RefreshResponse?.RefreshToken, RefreshResponse?.ExpiresIn)
                        Return TryApplyRefreshedSession(RefreshResponse.IdToken, RefreshResponse.RefreshToken, RefreshResponse.ExpiresIn, RefreshResponse.UserId, CurrentRefreshToken, CurrentSessionVersion)
                    End Using
                End Using
            Catch ex As OperationCanceledException When Not CancellationToken.IsCancellationRequested
                Throw FirebaseException.CreateTimeout(FirebaseServiceArea.Authentication, ex)
            End Try
        End Using
    End Function
    Private Function TokenNeedsRefresh() As Boolean
        SyncLock _SessionLock
            Return String.IsNullOrWhiteSpace(_Client.Token) OrElse _TokenExpirationUtc <= DateTime.UtcNow.Add(RefreshThreshold)
        End SyncLock
    End Function
    Private Sub ApplySession(IdToken As String, RefreshToken As String, ExpiresIn As String, UserId As String, Email As String, Version As Long, Automatic As Boolean)
        Dim Seconds As Integer = ParseExpirationSeconds(ExpiresIn)
        SyncLock _SessionLock
            If Version <> _SessionVersion Then Throw FirebaseException.CreateAuthenticationRequired()
            If Not Automatic Then _AutoLoginCredentials = Nothing
            _SessionVersion += 1
            _Client.Token = IdToken
            _RefreshToken = RefreshToken
            _TokenExpirationUtc = DateTime.UtcNow.AddSeconds(Seconds)
            If Not String.IsNullOrWhiteSpace(UserId) Then _UserId = UserId
            If Email IsNot Nothing Then _Email = Email
        End SyncLock
    End Sub
    Private Function TryApplyRefreshedSession(IdToken As String, RefreshToken As String, ExpiresIn As String, UserId As String, ExpectedRefreshToken As String, ExpectedSessionVersion As Long) As Boolean
        Dim Seconds As Integer = ParseExpirationSeconds(ExpiresIn)
        SyncLock _SessionLock
            If _SessionVersion <> ExpectedSessionVersion OrElse Not String.Equals(_RefreshToken, ExpectedRefreshToken, StringComparison.Ordinal) Then
                Return Not String.IsNullOrWhiteSpace(_Client.Token) AndAlso _TokenExpirationUtc > DateTime.UtcNow
            End If
            _SessionVersion += 1
            _Client.Token = IdToken
            _RefreshToken = RefreshToken
            _TokenExpirationUtc = DateTime.UtcNow.AddSeconds(Seconds)
            If Not String.IsNullOrWhiteSpace(UserId) Then _UserId = UserId
            Return True
        End SyncLock
    End Function
    Private Shared Sub ValidateSessionResponse(IdToken As String, RefreshToken As String, ExpiresIn As String)
        If String.IsNullOrWhiteSpace(IdToken) Then Throw FirebaseException.CreateInvalidResponse(FirebaseServiceArea.Authentication, "Firebase Authentication did not return an ID token.")
        If String.IsNullOrWhiteSpace(RefreshToken) Then Throw FirebaseException.CreateInvalidResponse(FirebaseServiceArea.Authentication, "Firebase Authentication did not return a refresh token.")
        ParseExpirationSeconds(ExpiresIn)
    End Sub
    Private Shared Function ParseExpirationSeconds(Value As String) As Integer
        Dim Seconds As Integer
        If Not Integer.TryParse(Value, Globalization.NumberStyles.None, Globalization.CultureInfo.InvariantCulture, Seconds) OrElse Seconds <= 0 Then Throw FirebaseException.CreateInvalidResponse(FirebaseServiceArea.Authentication, "Firebase Authentication returned an invalid token expiration value.")
        Return Seconds
    End Function
End Class
