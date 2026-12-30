Imports System.Drawing
Imports System.Drawing.Drawing2D
Imports System.Windows.Forms

Partial Public Class EmailBox
    Private Class Token
        Public Index As Integer
        Public Bounds As Rectangle
        Public CloseBounds As Rectangle
        Public Truncated As Boolean
    End Class

    Private ReadOnly _Tokens As New List(Of Token)
    Private _Arranging As Boolean
    Private _RowHeight As Integer
    Private Const Flags As TextFormatFlags = TextFormatFlags.NoPrefix Or TextFormatFlags.NoPadding Or TextFormatFlags.SingleLine

    Private Function Pixels(Value As Integer) As Integer
        Return CInt(Value * DeviceDpi / 96.0)
    End Function

    Private Function Measure(Value As String) As Integer
        Return TextRenderer.MeasureText(Value, Font, Size.Empty, Flags).Width
    End Function

    ' The insertion point is a slot before item Position, including the slot after the list.
    Private Function Flow(Available As Integer, ByRef EditorBounds As Rectangle) As Integer
        _Tokens.Clear()
        Dim Start = Padding.Left + 1
        Dim Limit = Start + Math.Max(1, Available)
        Dim X = Start, Y = Padding.Top + 1
        Dim Gap = Pixels(TokenSpacing)
        Dim CloseWidth = If(_ReadOnly, 0, Math.Max(Font.Height, Pixels(16)))
        Dim Inset = Pixels(TokenPadding.Horizontal)
        _RowHeight = Math.Max(Font.Height, _Editor.PreferredHeight) + Pixels(TokenPadding.Vertical) + 2
        For I = 0 To Count
            If I = _Position Then
                Dim Last = I = Count OrElse (_Editing AndAlso I = Count - 1)
                Dim Desired = Math.Max(Pixels(If(Last, 45, 14)), Measure(_Editor.Text) + Pixels(9))
                If X > Start AndAlso X + Math.Min(Desired, Pixels(80)) > Limit Then
                    X = Start
                    Y += _RowHeight + Gap
                End If
                Dim W = If(Last, Limit - X, Math.Min(Desired, Limit - X))
                EditorBounds = New Rectangle(X, Y + (_RowHeight - _Editor.PreferredHeight) \ 2, W, _Editor.PreferredHeight)
                X += W + Gap
                If _Editing Then Continue For
            End If
            If I = Count Then Exit For
            Dim FullWidth = Measure(_Items(I)) + Inset + CloseWidth + 2
            If X > Start AndAlso X + FullWidth > Limit Then
                X = Start
                Y += _RowHeight + Gap
            End If
            Dim WidthUsed = Math.Min(FullWidth, Limit - Start)
            Dim Bounds As New Rectangle(X, Y, WidthUsed, _RowHeight)
            Dim Close As Rectangle = Rectangle.Empty
            If CloseWidth > 0 Then Close = New Rectangle(Math.Max(X, Bounds.Right - CloseWidth), Y, Math.Min(WidthUsed, CloseWidth), _RowHeight)
            _Tokens.Add(New Token With {.Index = I, .Bounds = Bounds, .CloseBounds = Close, .Truncated = WidthUsed < FullWidth})
            X += WidthUsed + Gap
        Next
        Return Y + _RowHeight + Padding.Bottom + 1
    End Function

    Private Sub Arrange(Optional Reveal As Boolean = True)
        If _Arranging OrElse _Scroll Is Nothing OrElse _Editor Is Nothing OrElse IsDisposed OrElse Disposing Then Return
        _Arranging = True
        Try
            Dim Area As Rectangle
            Dim Available = ClientSize.Width - Padding.Horizontal - 2
            Dim Needed = Flow(Available, Area)
            If AutoHeight AndAlso Height <> Needed Then Height = Needed
            Dim Scrollable = Needed > ClientSize.Height
            _Scroll.Visible = Scrollable
            Dim Offset = 0
            If Scrollable Then
                _Scroll.SetBounds(ClientSize.Width - _Scroll.Width - 1, 1, _Scroll.Width, Math.Max(1, ClientSize.Height - 2))
                Needed = Flow(Available - _Scroll.Width, Area)
                _Scroll.Maximum = Needed - 1
                _Scroll.LargeChange = Math.Max(1, ClientSize.Height)
                _Scroll.SmallChange = _RowHeight + Pixels(TokenSpacing)
                Offset = Math.Min(_Scroll.Value, Needed - ClientSize.Height)
                If Reveal Then
                    Offset = Math.Max(Offset, Area.Bottom - ClientSize.Height + 2)
                    Offset = Math.Max(0, Math.Min(Offset, Area.Top - 2))
                    If _Position = 0 Then Offset = 0
                    If _Position = Count AndAlso Area.Top >= Needed - ClientSize.Height Then Offset = Needed - ClientSize.Height
                End If
                _Scroll.Value = Math.Min(Offset, Needed - ClientSize.Height)
                For Each Item In _Tokens
                    Item.Bounds.Offset(0, -Offset)
                    Item.CloseBounds.Offset(0, -Offset)
                Next
                Area.Offset(0, -Offset)
            End If
            _Editor.Bounds = Area
            _Editor.BackColor = BackColor
            _Editor.ForeColor = If(_ErrorText <> "" AndAlso _Editor.TextLength > 0, InvalidEmailForeColor, ForeColor)
            _Editor.Invalidate()
            Invalidate()
        Finally
            _Arranging = False
        End Try
    End Sub

    Private Function NearestPosition(Location As Point) As Integer
        For Each Item In _Tokens
            If Location.Y < Item.Bounds.Top OrElse
                (Location.Y < Item.Bounds.Bottom AndAlso Location.X < Item.Bounds.Left + Item.Bounds.Width \ 2) Then Return Item.Index
        Next
        Return Count
    End Function

    Protected Overrides Sub OnSizeChanged(E As EventArgs)
        MyBase.OnSizeChanged(E)
        Arrange()
    End Sub

    Protected Overrides Sub OnPaddingChanged(E As EventArgs)
        MyBase.OnPaddingChanged(E)
        Arrange()
    End Sub

    Protected Overrides Sub OnFontChanged(E As EventArgs)
        MyBase.OnFontChanged(E)
        Arrange()
    End Sub

    Protected Overrides Sub OnDpiChangedAfterParent(E As EventArgs)
        MyBase.OnDpiChangedAfterParent(E)
        Arrange()
    End Sub

    Protected Overrides Sub OnForeColorChanged(E As EventArgs)
        MyBase.OnForeColorChanged(E)
        Arrange()
    End Sub

    Protected Overrides Sub OnBackColorChanged(E As EventArgs)
        MyBase.OnBackColorChanged(E)
        Arrange()
    End Sub

    Protected Overrides Sub OnMouseWheel(E As MouseEventArgs)
        If _Scroll.Visible Then
            _Scroll.Value = Math.Max(0, Math.Min(_Scroll.Maximum - _Scroll.LargeChange + 1, _Scroll.Value - Math.Sign(E.Delta) * _Scroll.SmallChange))
        Else
            MyBase.OnMouseWheel(E)
        End If
    End Sub

    Private Shared Sub DrawFrame(G As Graphics, Bounds As Rectangle, Radius As Integer, Fill As Color, Outline As Color)
        If Bounds.Width < 2 OrElse Bounds.Height < 2 Then Return
        Dim D = Math.Min(2 * Radius, Math.Min(Bounds.Width, Bounds.Height) - 1)
        Using Path As New GraphicsPath(), Brush As New SolidBrush(Fill), Stroke As New Pen(Outline)
            If D = 0 Then
                Path.AddRectangle(New Rectangle(Bounds.X, Bounds.Y, Bounds.Width - 1, Bounds.Height - 1))
            Else
                Path.AddArc(Bounds.X, Bounds.Y, D, D, 180, 90)
                Path.AddArc(Bounds.Right - D - 1, Bounds.Y, D, D, 270, 90)
                Path.AddArc(Bounds.Right - D - 1, Bounds.Bottom - D - 1, D, D, 0, 90)
                Path.AddArc(Bounds.X, Bounds.Bottom - D - 1, D, D, 90, 90)
                Path.CloseFigure()
            End If
            If Not Fill.IsEmpty Then G.FillPath(Brush, Path)
            G.DrawPath(Stroke, Path)
        End Using
    End Sub

    Protected Overrides Sub OnPaint(E As PaintEventArgs)
        MyBase.OnPaint(E)
        Dim G = E.Graphics
        G.SmoothingMode = SmoothingMode.AntiAlias
        For Each Item In _Tokens
            If Not E.ClipRectangle.IntersectsWith(Item.Bounds) Then Continue For
            Dim Selected = _AllSelected OrElse Item.Index = _Selected
            Dim Ink = If(Enabled, If(Selected, TokenSelectedForeColor, TokenForeColor), SystemColors.GrayText)
            DrawFrame(G, Item.Bounds, Pixels(TokenBorderRadius), If(Selected, TokenSelectedBackColor, TokenBackColor), TokenBorderColor)
            Dim Label = Item.Bounds
            Label.X += Pixels(TokenPadding.Left) + 1
            Label.Y += Pixels(TokenPadding.Top) + 1
            Label.Width -= Pixels(TokenPadding.Horizontal) + Item.CloseBounds.Width + 2
            Label.Height -= Pixels(TokenPadding.Vertical) + 2
            If Label.Width > 0 Then TextRenderer.DrawText(G, _Items(Item.Index), Font, Label, Ink, Flags Or TextFormatFlags.VerticalCenter Or TextFormatFlags.EndEllipsis)
            If Not _ReadOnly Then TextRenderer.DrawText(G, "×", Font, Item.CloseBounds, Ink, Flags Or TextFormatFlags.HorizontalCenter Or TextFormatFlags.VerticalCenter)
        Next
        DrawFrame(G, ClientRectangle, Pixels(BorderRadius), Color.Empty, If(Enabled, If(ContainsFocus, FocusedBorderColor, BorderColor), SystemColors.ControlDark))
    End Sub
End Class
