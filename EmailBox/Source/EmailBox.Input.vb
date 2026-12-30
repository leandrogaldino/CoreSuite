Imports System.Drawing
Imports System.Windows.Forms

Partial Public Class EmailBox
    Private Class RecipientEditor
        Inherits TextBox
        Private ReadOnly _Owner As EmailBox

        Public Sub New(Owner As EmailBox)
            _Owner = Owner
            BorderStyle = BorderStyle.None
            MaxLength = 0
            TabStop = False
        End Sub

        Protected Overrides Function ProcessCmdKey(ByRef Msg As Message, KeyData As Keys) As Boolean
            Return _Owner.HandleKey(KeyData) OrElse MyBase.ProcessCmdKey(Msg, KeyData)
        End Function

        Protected Overrides Sub OnKeyPress(E As KeyPressEventArgs)
            If E.KeyChar = ";"c OrElse E.KeyChar = ","c Then
                If Not [ReadOnly] Then _Owner.Confirm()
                E.Handled = True
            ElseIf Not Char.IsControl(E.KeyChar) AndAlso Not [ReadOnly] AndAlso _Owner._AllSelected Then
                _Owner.Clear()
            End If
            MyBase.OnKeyPress(E)
        End Sub

        Protected Overrides Sub OnMouseDown(E As MouseEventArgs)
            If E.Button = MouseButtons.Left Then _Owner.DeselectTokens()
            MyBase.OnMouseDown(E)
        End Sub

        Protected Overrides Sub WndProc(ByRef M As Message)
            Const WM_PASTE = &H302, WM_COPY = &H301, WM_CUT = &H300, WM_CLEAR = &H303
            Select Case M.Msg
                Case WM_PASTE
                    If Not [ReadOnly] Then _Owner.PasteClipboard()
                    Return
                Case WM_COPY, WM_CUT, WM_CLEAR
                    If _Owner.HasSelection Then
                        If M.Msg <> WM_CLEAR AndAlso Not _Owner.CopySelection() Then Return
                        If M.Msg <> WM_COPY AndAlso Not [ReadOnly] Then _Owner.DeleteSelection()
                        Return
                    End If
            End Select
            MyBase.WndProc(M)
            Const WM_PAINT = &HF
            If M.Msg = WM_PAINT AndAlso TextLength = 0 AndAlso _Owner.Count = 0 AndAlso _Owner.PlaceholderText <> "" Then
                Using G = CreateGraphics()
                    TextRenderer.DrawText(G, _Owner.PlaceholderText, Font, ClientRectangle, _Owner.PlaceholderForeColor, Flags Or TextFormatFlags.EndEllipsis)
                End Using
            End If
        End Sub
    End Class

    Private ReadOnly Property HasSelection As Boolean
        Get
            Return _AllSelected OrElse _Selected >= 0
        End Get
    End Property

    Private Sub DeselectTokens()
        _Selected = -1
        _AllSelected = False
        Invalidate()
    End Sub

    Private Sub PasteClipboard()
        Try
            PasteText(Clipboard.GetText())
        Catch ex As Runtime.InteropServices.ExternalException
            System.Media.SystemSounds.Beep.Play()
        End Try
    End Sub

    Private Function CopySelection() As Boolean
        Dim Values As New List(Of String)
        For I = 0 To Count
            If I = _Position AndAlso _Editor.SelectionLength > 0 Then Values.Add(_Editor.SelectedText)
            If I < Count AndAlso (_AllSelected OrElse _Selected = I) AndAlso Not (_Editing AndAlso I = _Position) Then Values.Add(_Items(I))
        Next
        If Values.Count = 0 Then Return False
        Try
            Clipboard.SetText(String.Join("; ", Values))
            Return True
        Catch ex As Runtime.InteropServices.ExternalException
            System.Media.SystemSounds.Beep.Play()
            Return False
        End Try
    End Function

    Private Sub DeleteSelection()
        If _AllSelected Then
            Clear()
        ElseIf _Selected >= 0 Then
            RemoveAt(_Selected)
        End If
    End Sub

    Private Sub PasteText(Value As String)
        If _ReadOnly OrElse Value.Length = 0 Then Return
        If _AllSelected Then
            ReplaceAll(Value.Split(Separators), False)
            Return
        End If
        Dim Start = _Editor.SelectionStart
        Dim Combined = _Editor.Text.Remove(Start, _Editor.SelectionLength).Insert(Start, Value)
        If Value.IndexOfAny(Separators) < 0 AndAlso _Editor.TextLength > _Editor.SelectionLength Then
            _Editor.SelectedText = Value
        Else
            DeselectTokens()
            ApplyValues(Combined.Split(Separators), Emails)
        End If
    End Sub

    Private Function HandleKey(KeyData As Keys) As Boolean
        Select Case KeyData
            Case Keys.Control Or Keys.A
                _AllSelected = True
                _Selected = -1
                _Editor.SelectAll()
                Invalidate()
            Case Keys.Control Or Keys.C, Keys.Control Or Keys.X, Keys.Control Or Keys.Insert, Keys.Shift Or Keys.Delete
                If Not HasSelection Then Return False
                If Not CopySelection() Then Return True
                If Not _ReadOnly AndAlso (KeyData = (Keys.Control Or Keys.X) OrElse KeyData = (Keys.Shift Or Keys.Delete)) Then DeleteSelection()
            Case Keys.Control Or Keys.V, Keys.Shift Or Keys.Insert
                If Not _ReadOnly Then PasteClipboard()
            Case Keys.Enter
                If _ReadOnly OrElse (_Editor.TextLength = 0 AndAlso Not _Editing) Then Return False
                Confirm()
            Case Keys.Escape
                If _Editing Then
                    RestoreDraft()
                    SetFeedback(New List(Of EmailEventArgs))
                    Publish(Emails)
                ElseIf Not HasSelection Then
                    Return False
                End If
                DeselectTokens()
            Case Keys.Back, Keys.Delete
                If _ReadOnly Then Return True
                If HasSelection Then
                    DeleteSelection()
                ElseIf _Editor.TextLength > 0 OrElse _Editing Then
                    Return False
                ElseIf KeyData = Keys.Back AndAlso _Position > 0 Then
                    RemoveAt(_Position - 1)
                ElseIf KeyData = Keys.Delete AndAlso _Position < Count Then
                    RemoveAt(_Position)
                End If
            Case Keys.Left, Keys.Right, Keys.Home, Keys.End
                If _Editor.TextLength > 0 OrElse _Editing Then Return False
                Select Case KeyData
                    Case Keys.Home
                        _Position = 0
                    Case Keys.End
                        _Position = Count
                    Case Keys.Left
                        _Position = If(_Selected >= 0, _Selected, Math.Max(0, _Position - 1))
                    Case Keys.Right
                        _Position = If(_Selected >= 0, _Selected + 1, Math.Min(Count, _Position + 1))
                End Select
                DeselectTokens()
                Arrange()
            Case Else
                Return False
        End Select
        Return True
    End Function

    Protected Overrides Sub OnEnter(E As EventArgs)
        MyBase.OnEnter(E)
        If _Editor.CanFocus Then _Editor.Focus()
        Arrange()
    End Sub

    ' Tab and Shift+Tab use normal container navigation. Commit only on actual exit.
    Protected Overrides Sub OnLeave(E As EventArgs)
        If Not _ReadOnly Then Confirm()
        DeselectTokens()
        MyBase.OnLeave(E)
    End Sub

    Protected Overrides Sub OnMouseDown(E As MouseEventArgs)
        MyBase.OnMouseDown(E)
        If E.Button <> MouseButtons.Left Then Return
        Dim Hit = _Tokens.FirstOrDefault(Function(T) T.Bounds.Contains(E.Location))
        Dim Position = NearestPosition(E.Location)
        _Editor.Focus()
        DeselectTokens()
        _Editor.SelectionLength = 0
        If Hit Is Nothing Then
            If Not _Editing Then _Position = Position
            Arrange()
        ElseIf Hit.CloseBounds.Contains(E.Location) AndAlso Not _ReadOnly Then
            If E.Clicks = 1 Then RemoveAt(Hit.Index)
        ElseIf E.Clicks = 2 AndAlso Not _ReadOnly Then
            BeginEditing(Hit.Index)
        Else
            _Selected = Hit.Index
            Invalidate()
        End If
    End Sub

    Private Sub BeginEditing(Index As Integer)
        If _Editing Then Return
        _Draft = _Editor.Text
        _DraftPosition = _Position
        _Editing = True
        _Position = Index
        SetFeedback(New List(Of EmailEventArgs))
        SetEditor(_Items(Index))
        _Editor.SelectAll()
        Arrange()
    End Sub

    Protected Overrides Sub OnMouseMove(E As MouseEventArgs)
        MyBase.OnMouseMove(E)
        Dim Hit = _Tokens.FirstOrDefault(Function(T) T.Bounds.Contains(E.Location))
        Cursor = If(Hit Is Nothing, Cursors.IBeam, Cursors.Hand)
        Dim Hint = If(Hit IsNot Nothing AndAlso Hit.Truncated, _Items(Hit.Index), "")
        If _Tip.GetToolTip(Me) <> Hint Then _Tip.SetToolTip(Me, Hint)
    End Sub
End Class
