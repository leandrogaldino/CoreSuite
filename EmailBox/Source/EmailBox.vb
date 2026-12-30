Imports System.ComponentModel
Imports System.Drawing
Imports System.Net.Mail
Imports System.Windows.Forms

''' <summary>Edits an ordered list of simple email addresses with a single native text editor.</summary>
''' <remarks>
''' Configure ChangeTracker with SetTrackChanges(Me, True) and SetTrackedProperties(Me, "Text,PendingText").
''' Call AcceptChanges after loading and check HasChanges before closing the form.
''' Use ValidationProvider.SetRequired for mandatory recipients. Call ValidateEmails in
''' ValidationValueRequested before returning Text, then reject unresolved input in ValidatingControl.
''' See Tests.Form1.ConfigureRecipients for the complete wiring.
''' </remarks>
<DefaultEvent("EmailsChanged"), DefaultProperty("Text"), DefaultBindingProperty("Text"),
 DesignerCategory("Code"), ToolboxItem(True), Description("Edits email recipients as removable tokens.")>
Partial Public Class EmailBox
    Inherits UserControl

    Private ReadOnly _Items As New List(Of String)
    Private Shared ReadOnly Comparer As StringComparer = StringComparer.OrdinalIgnoreCase
    Private Shared ReadOnly Separators As Char() = {","c, ";"c, ChrW(13), ChrW(10)}
    Private ReadOnly _Editor As New RecipientEditor(Me)
    Private ReadOnly _Tip As New ToolTip()
    Private ReadOnly _Scroll As New VScrollBar With {.TabStop = False, .Visible = False}
    Private _Position As Integer
    Private _Selected As Integer = -1
    Private _AllSelected As Boolean
    Private _Editing As Boolean
    Private _Draft As String = ""
    Private _DraftPosition As Integer
    Private _Updating As Boolean
    Private _PreviousPending As String = ""
    Private _KeepDuplicatesPending As Boolean
    Private _MaxEmails As Integer
    Private _ReadOnly As Boolean
    Private _ErrorText As String = ""

    Public Sub New()
        DoubleBuffered = True
        SetStyle(ControlStyles.ResizeRedraw, True)
        BackColor = SystemColors.Window
        ForeColor = SystemColors.WindowText
        Controls.AddRange({_Editor, _Scroll})
        AddHandler _Editor.TextChanged, AddressOf EditorChanged
        AddHandler _Scroll.ValueChanged, Sub() Arrange(False)
        Arrange()
    End Sub

    Public Event EmailAdded As EventHandler(Of EmailEventArgs)
    Public Event EmailRemoved As EventHandler(Of EmailEventArgs)
    Public Event InvalidEmail As EventHandler(Of EmailEventArgs)
    Public Event EmailsChanged As EventHandler
    Public Event PendingTextChanged As EventHandler

    <Browsable(False), DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
    Public ReadOnly Property Count As Integer
        Get
            Return _Items.Count
        End Get
    End Property

    <Browsable(False), DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
    Public Property Emails As String()
        Get
            Return _Items.ToArray()
        End Get
        Set(value As String())
            ReplaceAll(If(value, Array.Empty(Of String)()))
        End Set
    End Property

    ''' <summary>Only confirmed recipients. Call ValidateEmails before saving.</summary>
    <Browsable(True), Bindable(True), DefaultValue(""), Category("Data"),
     DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)>
    Public Overrides Property Text As String
        Get
            Return If(_Items Is Nothing, "", String.Join("; ", _Items))
        End Get
        Set(value As String)
            ReplaceAll(If(value, "").Split(Separators))
        End Set
    End Property

    ''' <summary>Track this property together with Text to detect unconfirmed edits.</summary>
    <Browsable(False), DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
    Public ReadOnly Property PendingText As String
        Get
            If Not _Editing Then Return _Editor.Text
            If _Editor.Text = _Items(_Position) Then Return _Draft
            Return _Draft & vbLf & _Editor.Text
        End Get
    End Property

    <Category("Behavior"), DefaultValue(False), Description("Allows repeated addresses.")>
    Public Property AllowDuplicates As Boolean

    <Category("Behavior"), DefaultValue(0), Description("Maximum recipients, or zero for unlimited.")>
    Public Property MaxEmails As Integer
        Get
            Return _MaxEmails
        End Get
        Set(value As Integer)
            If value < 0 Then Throw New ArgumentOutOfRangeException(NameOf(value))
            _MaxEmails = value
        End Set
    End Property

    <Category("Behavior"), DefaultValue(False), Description("Prevents interactive changes while allowing selection and copying.")>
    Public Property [ReadOnly] As Boolean
        Get
            Return _ReadOnly
        End Get
        Set(value As Boolean)
            _ReadOnly = value
            _Editor.ReadOnly = value
            Arrange()
        End Set
    End Property

    Public Function ContainsEmail(Email As String) As Boolean
        Return _Items.Contains(If(Email, "").Trim(), Comparer)
    End Function

    Private Function Rejection(Value As String, Index As Integer) As String
        Try
            Dim Address As New MailAddress(Value)
            If Address.Address <> Value OrElse Address.DisplayName <> "" OrElse
               Value.IndexOfAny(Separators) >= 0 OrElse Value.Any(AddressOf Char.IsWhiteSpace) OrElse
               Address.User.StartsWith(".") OrElse Address.User.EndsWith(".") OrElse
               Value.Contains("..") OrElse Not Address.Host.Contains(".") OrElse
               Address.Host.Any(Function(Ch) Not Char.IsLetterOrDigit(Ch) AndAlso Ch <> "."c AndAlso Ch <> "-"c) OrElse
               Address.Host.Split("."c).Any(Function(Label) Label = "" OrElse Label.StartsWith("-") OrElse Label.EndsWith("-")) Then
                Return "Endereço inválido"
            End If
        Catch ex As FormatException
            Return "Endereço inválido"
        End Try
        If Not AllowDuplicates Then
            For I = 0 To Count - 1
                If I <> Index AndAlso Comparer.Equals(Value, _Items(I)) Then Return DuplicateReason
            Next
        End If
        If MaxEmails > 0 AndAlso Count >= MaxEmails AndAlso Index < 0 Then Return "Limite de destinatários atingido"
        Return ""
    End Function

    Private Const DuplicateReason As String = "Endereço duplicado"

    Public Function AddEmail(Email As String) As Boolean
        Dim Value = If(Email, "").Trim()
        If Value = "" Then Return False
        Dim Reason = Rejection(Value, -1)
        If Reason <> "" Then
            RaiseEvent InvalidEmail(Me, New EmailEventArgs(Value, Reason))
            Return False
        End If
        Dim Before = Emails
        If _Position = Count Then _Position += 1
        DeselectTokens()
        _Items.Add(Value)
        Publish(Before)
        Return True
    End Function

    Public Function RemoveEmail(Email As String) As Boolean
        Dim Index = _Items.FindIndex(Function(Item) Comparer.Equals(Item, If(Email, "").Trim()))
        If Index < 0 Then Return False
        RemoveAt(Index)
        Return True
    End Function

    Private Sub RemoveAt(Index As Integer)
        Dim Before = Emails
        If _Editing AndAlso Index = _Position Then RestoreDraft()
        _Items.RemoveAt(Index)
        If Index < _Position Then _Position -= 1
        If Index < _DraftPosition Then _DraftPosition -= 1
        DeselectTokens()
        Publish(Before)
    End Sub

    Public Sub Clear()
        ReplaceAll(Array.Empty(Of String)())
    End Sub

    Private Sub ReplaceAll(Values As IEnumerable(Of String), Optional Assignment As Boolean = True)
        Dim Before = Emails
        _Items.Clear()
        _DraftPosition = 0
        _Position = 0
        _Editing = False
        _Draft = ""
        DeselectTokens()
        ApplyValues(Values, Before, Assignment)
    End Sub

    Private Sub SetEditor(Value As String)
        _Updating = True
        Try
            _Editor.Text = Value
            _Editor.Select(Value.Length, 0)
            _Editor.ClearUndo()
        Finally
            _Updating = False
        End Try
    End Sub

    Private Sub RestoreDraft()
        _Editing = False
        _Position = _DraftPosition
        SetEditor(_Draft)
        _Draft = ""
    End Sub

    Private Sub ApplyValues(Values As IEnumerable(Of String), Before As String(), Optional Assignment As Boolean = False)
        DeselectTokens()
        Dim Errors As New List(Of EmailEventArgs)
        Dim Remaining As New List(Of String)
        For Each Raw In Values
            Dim Value = If(Raw, "").Trim()
            If Value = "" Then Continue For
            Dim Reason = Rejection(Value, If(_Editing, _Position, -1))
            If Reason <> "" Then
                Errors.Add(New EmailEventArgs(Value, Reason))
                If Assignment OrElse Reason <> DuplicateReason OrElse _Editing Then Remaining.Add(Value)
            ElseIf _Editing Then
                _Items(_Position) = Value
                _Editing = False
                _Position += 1
            Else
                _Items.Insert(_Position, Value)
                If _Position < _DraftPosition Then _DraftPosition += 1
                _Position += 1
            End If
        Next
        _KeepDuplicatesPending = Assignment AndAlso Errors.Any(Function(Failure) Failure.Reason = DuplicateReason)
        If Not _Editing AndAlso _Draft <> "" Then
            _Position = _DraftPosition
            Remaining.Insert(0, _Draft)
            _Draft = ""
        End If
        SetEditor(String.Join("; ", Remaining))
        SetFeedback(Errors)
        Publish(Before)
        For Each Failure In Errors
            RaiseEvent InvalidEmail(Me, Failure)
        Next
    End Sub

    Private Sub SetFeedback(Errors As List(Of EmailEventArgs))
        _ErrorText = String.Join(Environment.NewLine, Errors.Select(Function(E) E.Email & " — " & E.Reason))
        _Editor.ForeColor = If(_ErrorText <> "" AndAlso _Editor.TextLength > 0, InvalidEmailForeColor, ForeColor)
        If _Editor.IsHandleCreated Then _Tip.Hide(_Editor)
        _Tip.SetToolTip(_Editor, _ErrorText)
        If _ErrorText <> "" AndAlso _Editor.Focused Then _Tip.Show(_ErrorText, _Editor, 0, _Editor.Height, 3500)
    End Sub

    Private Function Confirm() As Boolean
        If _Editing AndAlso String.IsNullOrWhiteSpace(_Editor.Text) Then
            SetFeedback(New List(Of EmailEventArgs))
            RestoreDraft()
            Publish(Emails)
        ElseIf _Editor.TextLength > 0 Then
            ApplyValues(_Editor.Text.Split(Separators), Emails, _KeepDuplicatesPending)
        End If
        Return Not _Editing AndAlso _Editor.TextLength = 0
    End Function

    ''' <summary>Commits pending input. An empty list is valid unless required by the form.</summary>
    Public Function ValidateEmails() As Boolean
        If _ReadOnly Then
            If _Editing OrElse _Editor.TextLength > 0 Then Return False
        Else
            Dim WasEditing = _Editing
            If Not Confirm() Then
                ' A successful replacement may have restored a previous draft.
                If Not WasEditing OrElse _Editing Then Return False
                If Not Confirm() Then Return False
            End If
        End If
        Return (MaxEmails = 0 OrElse Count <= MaxEmails) AndAlso
            (AllowDuplicates OrElse Count = _Items.Distinct(Comparer).Count())
    End Function

    Private Sub EditorChanged(Sender As Object, E As EventArgs)
        If _Updating Then Return
        _KeepDuplicatesPending = False
        DeselectTokens()
        If _ErrorText <> "" Then SetFeedback(New List(Of EmailEventArgs))
        NotifyPending()
        Arrange()
    End Sub

    Private Sub NotifyPending()
        If PendingText = _PreviousPending Then Return
        _PreviousPending = PendingText
        RaiseEvent PendingTextChanged(Me, EventArgs.Empty)
    End Sub

    Private Sub Publish(Before As String())
        Arrange()
        NotifyPending()
        Dim After = Emails
        If Before.SequenceEqual(After) Then Return
        For Each Value In Difference(Before, After)
            RaiseEvent EmailRemoved(Me, New EmailEventArgs(Value))
        Next
        For Each Value In Difference(After, Before)
            RaiseEvent EmailAdded(Me, New EmailEventArgs(Value))
        Next
        OnTextChanged(EventArgs.Empty)
        RaiseEvent EmailsChanged(Me, EventArgs.Empty)
    End Sub

    Private Shared Iterator Function Difference(Source As String(), Other As String()) As IEnumerable(Of String)
        Dim Counts = Other.GroupBy(Function(S) S).ToDictionary(Function(G) G.Key, Function(G) G.Count())
        For Each Value In Source
            If Counts.ContainsKey(Value) AndAlso Counts(Value) > 0 Then
                Counts(Value) -= 1
            Else
                Yield Value
            End If
        Next
    End Function

    Protected Overrides Sub Dispose(Disposing As Boolean)
        If Disposing Then _Tip?.Dispose()
        MyBase.Dispose(Disposing)
    End Sub
End Class

''' <summary>Identifies a recipient and, for rejected input, its reason.</summary>
Public Class EmailEventArgs
    Inherits EventArgs
    Public ReadOnly Property Email As String
    Public ReadOnly Property Reason As String

    Public Sub New(Email As String, Optional Reason As String = "")
        Me.Email = Email
        Me.Reason = Reason
    End Sub
End Class
