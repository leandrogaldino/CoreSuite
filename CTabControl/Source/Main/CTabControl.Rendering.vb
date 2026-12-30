Imports System.Collections.Generic
Imports System.Drawing
Imports System.Drawing.Drawing2D
Imports System.Windows.Forms

Partial Public Class CTabControl
    Private ReadOnly _TabRects As New List(Of Rectangle)()
    Private _HeadersDirty As Boolean = True
    Private _Viewport As Rectangle
    Private _PreviousButton As Rectangle
    Private _NextButton As Rectangle
    Private _TotalHeaderWidth As Integer
    Private _ScrollOffset As Integer

    Private Const CaptionFlags As TextFormatFlags = TextFormatFlags.SingleLine Or TextFormatFlags.NoPrefix Or TextFormatFlags.NoPadding

    Private Function ScalePixel(Value As Integer) As Integer
        Return CInt(Math.Round(Value * CDbl(Math.Max(96, DeviceDpi)) / 96.0, MidpointRounding.AwayFromZero))
    End Function

    Private Function EffectiveHeaderHeight() As Integer
        Dim Height As Integer = ScalePixel(_HeaderHeight)
        Using SelectedFont = CreateSelectedFont()
            Dim FontHeight = CInt(Math.Ceiling(Math.Max(Font.GetHeight(DeviceDpi), SelectedFont.GetHeight(DeviceDpi))))
            Height = Math.Max(Height, FontHeight + ScalePixel(12))
        End Using
        If _ImageList IsNot Nothing Then Height = Math.Max(Height, _ImageList.ImageSize.Height + ScalePixel(12))
        Return Math.Min(ClientSize.Height, Math.Max(0, Height))
    End Function

    Private ReadOnly Property HeaderBounds As Rectangle
        Get
            Return New Rectangle(0, 0, ClientSize.Width, EffectiveHeaderHeight())
        End Get
    End Property

    Private ReadOnly Property PageFrameBounds As Rectangle
        Get
            Dim Top = HeaderBounds.Bottom
            Return New Rectangle(0, Top, ClientSize.Width, Math.Max(0, ClientSize.Height - Top))
        End Get
    End Property

    ''' <summary>The actual content area, excluding the header, optional border and Padding.</summary>
    Public Overrides ReadOnly Property DisplayRectangle As Rectangle
        Get
            Return PageBounds
        End Get
    End Property

    Private ReadOnly Property PageBounds As Rectangle
        Get
            ' A base constructor may query the display rectangle before our fields exist.
            If _Pages Is Nothing Then Return MyBase.DisplayRectangle
            Dim Area = PageFrameBounds
            Dim Border = If(ShowPageBorder, ScalePixel(1), 0)
            Dim Left = Math.Min(Area.Right, Area.Left + Border + Padding.Left)
            Dim Top = Math.Min(Area.Bottom, Area.Top + Border + Padding.Top)
            Dim Right = Math.Max(Left, Area.Right - Border - Padding.Right)
            Dim Bottom = Math.Max(Top, Area.Bottom - Border - Padding.Bottom)
            Return Rectangle.FromLTRB(Left, Top, Right, Bottom)
        End Get
    End Property

    Friend Sub RefreshHeaders()
        If _Pages Is Nothing OrElse Disposing OrElse IsDisposed Then Return
        _HeadersDirty = True
        LayoutPages()
        EnsureSelectedVisible()
        If _HotIndex >= 0 AndAlso IsHandleCreated Then UpdateHeaderHover(PointToClient(MousePosition))
        Invalidate()
    End Sub

    Private Sub EnsureHeaderLayout()
        If Not _HeadersDirty OrElse _Pages Is Nothing Then Return
        _HeadersDirty = False
        _TabRects.Clear()
        Dim Header = HeaderBounds
        Dim X As Integer = 0
        Dim Gap = ScalePixel(TabSpacing)
        Dim HorizontalPadding = ScalePixel(TabHorizontalPadding)
        Dim Graphics As Graphics = Nothing
        Try
            If IsHandleCreated Then Graphics = CreateGraphics()
            Using SelectedFont = CreateSelectedFont()
                For Each Page As CTabPage In TabPages
                    Dim NormalSize = MeasureCaption(Graphics, Page.Text, Font)
                    Dim SelectedSize = MeasureCaption(Graphics, Page.Text, SelectedFont)
                    Dim Width = Math.Max(NormalSize.Width, SelectedSize.Width) + 2 * HorizontalPadding + ScalePixel(2)
                    If GetTabImageIndex(Page) >= 0 Then
                        Width += _ImageList.ImageSize.Width
                        If Page.Text.Length > 0 Then Width += ScalePixel(6)
                    End If
                    Width += ValidationWidth(Page)
                    Width = Math.Max(ScalePixel(36), Width)
                    _TabRects.Add(New Rectangle(X, Header.Top, Width, Header.Height))
                    X += Width + Gap
                Next
            End Using
        Finally
            If Graphics IsNot Nothing Then Graphics.Dispose()
        End Try
        _TotalHeaderWidth = Math.Max(0, X - Gap)
        Dim Inset = Math.Min(ScalePixel(4), Header.Width \ 2)
        _Viewport = Rectangle.FromLTRB(Inset, Header.Top, Math.Max(Inset, Header.Right - Inset), Header.Bottom)
        _PreviousButton = Rectangle.Empty
        _NextButton = Rectangle.Empty
        If _TotalHeaderWidth > _Viewport.Width AndAlso _Viewport.Width >= 3 Then
            Dim ButtonWidth = Math.Min(ScalePixel(28), _Viewport.Width \ 3)
            _PreviousButton = New Rectangle(_Viewport.Right - 2 * ButtonWidth, Header.Top, ButtonWidth, Header.Height)
            _NextButton = New Rectangle(_Viewport.Right - ButtonWidth, Header.Top, ButtonWidth, Header.Height)
            _Viewport.Width = Math.Max(0, _Viewport.Width - 2 * ButtonWidth)
        End If
        _ScrollOffset = Math.Max(0, Math.Min(_ScrollOffset, MaxScrollOffset))
    End Sub

    Private Shared Function MeasureCaption(Graphics As Graphics, Text As String, TextFont As Font) As Size
        If String.IsNullOrEmpty(Text) Then Return Size.Empty
        Dim Proposed As New Size(32767, 32767)
        If Graphics Is Nothing Then Return TextRenderer.MeasureText(Text, TextFont, Proposed, CaptionFlags)
        Return TextRenderer.MeasureText(Graphics, Text, TextFont, Proposed, CaptionFlags)
    End Function

    Private ReadOnly Property MaxScrollOffset As Integer
        Get
            Return Math.Max(0, _TotalHeaderWidth - _Viewport.Width)
        End Get
    End Property

    Private Sub EnsureSelectedVisible()
        EnsureHeaderLayout()
        Dim Index = SelectedIndex
        If Index < 0 OrElse Index >= _TabRects.Count OrElse _Viewport.Width <= 0 Then Return
        Dim Bounds = _TabRects(Index)
        If Bounds.Width > _Viewport.Width OrElse Bounds.Left < _ScrollOffset Then
            _ScrollOffset = Bounds.Left
        ElseIf Bounds.Right > _ScrollOffset + _Viewport.Width Then
            _ScrollOffset = Bounds.Right - _Viewport.Width
        End If
        _ScrollOffset = Math.Max(0, Math.Min(_ScrollOffset, MaxScrollOffset))
    End Sub

    ''' <summary>Returns the current header rectangle, before viewport clipping.</summary>
    Public Function GetTabRect(Index As Integer) As Rectangle
        EnsureHeaderLayout()
        If Index < 0 OrElse Index >= _TabRects.Count Then Throw New ArgumentOutOfRangeException(NameOf(Index))
        Dim Bounds = _TabRects(Index)
        Bounds.Offset(_Viewport.Left - _ScrollOffset, 0)
        Return Bounds
    End Function

    Private Function GetTabImageIndex(Page As CTabPage) As Integer
        If _ImageList Is Nothing Then Return -1
        Dim Index = If(Page.ImageKey.Length > 0, _ImageList.Images.IndexOfKey(Page.ImageKey), Page.ImageIndex)
        Return If(Index >= 0 AndAlso Index < _ImageList.Images.Count, Index, -1)
    End Function

    Protected Overrides Sub OnPaint(E As PaintEventArgs)
        If _Pages Is Nothing Then
            MyBase.OnPaint(E)
            Return
        End If
        EnsureHeaderLayout()
        Dim Header = HeaderBounds
        Using Brush As New SolidBrush(ResolveColor(HeaderBackColor, BackColor))
            E.Graphics.FillRectangle(Brush, Header)
        End Using
        If ShowHeaderSeparator AndAlso Header.Width > 0 AndAlso Header.Height > 0 Then
            Using Brush As New SolidBrush(ResolveColor(HeaderSeparatorColor, SystemColors.ControlDark))
                Dim Thickness = Math.Min(Header.Height, ScalePixel(1))
                E.Graphics.FillRectangle(Brush, 0, Header.Bottom - Thickness, Header.Width, Thickness)
            End Using
        End If
        If ShowPageBorder Then DrawPageBorder(E.Graphics)
        If _Viewport.Width > 0 AndAlso _Viewport.Height > 0 Then
            Dim State = E.Graphics.Save()
            Try
                E.Graphics.SetClip(_Viewport, CombineMode.Intersect)
                Using SelectedFont = CreateSelectedFont()
                    For Index As Integer = 0 To TabCount - 1
                        Dim Bounds = GetTabRect(Index)
                        If Bounds.IntersectsWith(_Viewport) Then DrawHeader(E.Graphics, Index, Bounds, SelectedFont)
                    Next
                End Using
            Finally
                E.Graphics.Restore(State)
            End Try
        End If
        DrawScrollButton(E.Graphics, _PreviousButton, False, _ScrollOffset > 0)
        DrawScrollButton(E.Graphics, _NextButton, True, _ScrollOffset < MaxScrollOffset)
        MyBase.OnPaint(E)
    End Sub

    Private Sub DrawPageBorder(Graphics As Graphics)
        Dim Frame = PageFrameBounds
        If Frame.Width <= 0 OrElse Frame.Height <= 0 Then Return
        Dim Thickness = Math.Min(ScalePixel(1), Math.Min(Frame.Width, Frame.Height))
        Using Brush As New SolidBrush(ResolveColor(PageBorderColor, SystemColors.ControlDark))
            Graphics.FillRectangle(Brush, Frame.Left, Frame.Top, Frame.Width, Thickness)
            Graphics.FillRectangle(Brush, Frame.Left, Frame.Bottom - Thickness, Frame.Width, Thickness)
            Graphics.FillRectangle(Brush, Frame.Left, Frame.Top, Thickness, Frame.Height)
            Graphics.FillRectangle(Brush, Frame.Right - Thickness, Frame.Top, Thickness, Frame.Height)
        End Using
    End Sub

    Private Sub DrawHeader(Graphics As Graphics, Index As Integer, Bounds As Rectangle, SelectedFont As Font)
        Dim Page = TabPages(Index)
        Dim Selected = Page Is _SelectedPage
        Dim Hot = Index = _HotIndex AndAlso Not Selected AndAlso Page.TabEnabled AndAlso Enabled
        Dim StripColor = ResolveColor(HeaderBackColor, BackColor)
        Dim Background = ResolveColor(Page.HeaderBackColor, ResolveColor(TabBackColor, StripColor))
        Dim Caption = ResolveColor(Page.HeaderForeColor, ResolveColor(TabForeColor, ForeColor))
        Dim Accent = ResolveColor(AccentColor, SystemColors.Highlight)
        Dim CaptionFont = If(Selected, SelectedFont, Font)
        If Selected Then
            Dim Fallback = If(HeaderStyle = CTabHeaderStyle.Rounded, Blend(StripColor, Accent, 0.12), StripColor)
            Background = ResolveColor(Page.SelectedHeaderBackColor, ResolveColor(SelectedTabBackColor, Fallback))
            Caption = ResolveColor(Page.SelectedHeaderForeColor, ResolveColor(SelectedTabForeColor, Accent))
        ElseIf Hot Then
            Background = ResolveColor(HotTabBackColor, Background)
            Caption = ResolveColor(HotTabForeColor, Caption)
        End If
        If Not Enabled OrElse Not Page.TabEnabled Then Caption = SystemColors.GrayText
        Dim Surface = Bounds
        If HeaderStyle = CTabHeaderStyle.Rounded Then
            Surface.Inflate(0, -ScalePixel(3))
        ElseIf ShowHeaderSeparator Then
            Surface.Height = Math.Max(0, Surface.Height - ScalePixel(1))
        End If
        If Surface.Width <= 0 OrElse Surface.Height <= 0 Then Return
        Using Brush As New SolidBrush(Background)
            If HeaderStyle = CTabHeaderStyle.Rounded AndAlso CornerRadius > 0 Then
                Dim State = Graphics.Save()
                Try
                    Graphics.SmoothingMode = SmoothingMode.AntiAlias
                    Using Path = CreateRoundedPath(Surface, ScalePixel(CornerRadius))
                        Graphics.FillPath(Brush, Path)
                    End Using
                Finally
                    Graphics.Restore(State)
                End Try
            Else
                Graphics.FillRectangle(Brush, Surface)
            End If
        End Using
        If Selected AndAlso HeaderStyle = CTabHeaderStyle.Underline Then
            Dim Thickness = Math.Min(Bounds.Height, ScalePixel(IndicatorThickness))
            Using Brush As New SolidBrush(Accent)
                Graphics.FillRectangle(Brush, Bounds.Left, Bounds.Bottom - Thickness, Bounds.Width, Thickness)
            End Using
        End If
        DrawCaption(Graphics, Page, Bounds, CaptionFont, Caption)
        If Selected AndAlso Focused AndAlso ShowFocusCues Then
            Dim FocusBounds = Bounds
            FocusBounds.Inflate(-ScalePixel(3), -ScalePixel(4))
            If FocusBounds.Width > 0 AndAlso FocusBounds.Height > 0 Then ControlPaint.DrawFocusRectangle(Graphics, FocusBounds, Caption, Background)
        End If
    End Sub

    Private Function ValidationWidth(Page As CTabPage) As Integer
        If Page.ValidationIcon Is Nothing Then Return 0
        Return ScalePixel(16) + If(Page.Text.Length > 0 OrElse GetTabImageIndex(Page) >= 0, ScalePixel(6), 0)
    End Function

    Private Sub DrawCaption(Graphics As Graphics, Page As CTabPage, Bounds As Rectangle, CaptionFont As Font, CaptionColor As Color)
        Dim Content = Bounds
        Content.Inflate(-ScalePixel(TabHorizontalPadding), -ScalePixel(3))
        If Content.Width <= 0 OrElse Content.Height <= 0 Then Return
        Dim ImageIndex = GetTabImageIndex(Page)
        Dim ImageWidth = If(ImageIndex >= 0, _ImageList.ImageSize.Width, 0)
        Dim Gap = If(ImageWidth > 0 AndAlso Page.Text.Length > 0, ScalePixel(6), 0)
        Dim Available = Content.Width - ImageWidth - Gap - ValidationWidth(Page)
        Dim TextWidth = If(Page.Text.Length = 0, 0, Math.Min(MeasureCaption(Graphics, Page.Text, CaptionFont).Width + ScalePixel(2), Math.Max(0, Available)))
        Dim X = Content.Left + Math.Max(0, (Available - TextWidth) \ 2)
        Dim Indicator = Page.ValidationIcon
        If Indicator IsNot Nothing Then
            Dim Side = Math.Min(ScalePixel(16), Content.Height)
            Dim Left = X + ImageWidth + Gap + TextWidth + ValidationWidth(Page) - ScalePixel(16)
            Graphics.DrawIcon(Indicator, New Rectangle(Left, Content.Top + (Content.Height - Side) \ 2, Side, Side))
        End If
        If ImageIndex >= 0 Then
            Dim Y = Content.Top + (Content.Height - _ImageList.ImageSize.Height) \ 2
            _ImageList.Draw(Graphics, X, Y, ImageIndex)
            X += ImageWidth + Gap
        End If
        If TextWidth <= 0 OrElse Page.Text.Length = 0 Then Return
        Dim TextBounds As New Rectangle(X, Content.Top, TextWidth, Content.Height)
        TextRenderer.DrawText(Graphics, Page.Text, CaptionFont, TextBounds, CaptionColor,
                              CaptionFlags Or TextFormatFlags.VerticalCenter Or TextFormatFlags.HorizontalCenter Or TextFormatFlags.EndEllipsis Or TextFormatFlags.PreserveGraphicsClipping)
    End Sub

    Private Sub DrawScrollButton(Graphics As Graphics, Bounds As Rectangle, Forward As Boolean, Available As Boolean)
        If Bounds.IsEmpty Then Return
        Dim Color = If(Available AndAlso Enabled, ForeColor, SystemColors.GrayText)
        Using Brush As New SolidBrush(ResolveColor(HeaderBackColor, BackColor))
            Graphics.FillRectangle(Brush, Bounds)
        End Using
        Dim X = Bounds.Left + Bounds.Width \ 2
        Dim Y = Bounds.Top + Bounds.Height \ 2
        Dim Delta = Math.Min(ScalePixel(4), Math.Min(Bounds.Width \ 3, Bounds.Height \ 3))
        If Delta <= 0 Then Return
        Dim Direction = If(Forward, 1, -1)
        Using Pen As New Pen(Color, Math.Max(1, ScalePixel(2)))
            Pen.StartCap = LineCap.Round
            Pen.EndCap = LineCap.Round
            Graphics.DrawLines(Pen, {New Point(X - Direction * Delta, Y - Delta), New Point(X + Direction * Delta, Y), New Point(X - Direction * Delta, Y + Delta)})
        End Using
    End Sub

    Private Shared Function Blend(Background As Color, Accent As Color, Amount As Double) As Color
        Return Color.FromArgb(CInt(Background.R + (Accent.R - Background.R) * Amount), CInt(Background.G + (Accent.G - Background.G) * Amount), CInt(Background.B + (Accent.B - Background.B) * Amount))
    End Function

    Private Shared Function CreateRoundedPath(Bounds As Rectangle, Radius As Integer) As GraphicsPath
        Dim Path As New GraphicsPath()
        Dim Diameter = Math.Min(Radius * 2, Math.Min(Bounds.Width, Bounds.Height))
        If Diameter < 2 Then
            Path.AddRectangle(Bounds)
        Else
            Path.AddArc(Bounds.Left, Bounds.Top, Diameter, Diameter, 180, 90)
            Path.AddArc(Bounds.Right - Diameter, Bounds.Top, Diameter, Diameter, 270, 90)
            Path.AddArc(Bounds.Right - Diameter, Bounds.Bottom - Diameter, Diameter, Diameter, 0, 90)
            Path.AddArc(Bounds.Left, Bounds.Bottom - Diameter, Diameter, Diameter, 90, 90)
            Path.CloseFigure()
        End If
        Return Path
    End Function

    Protected Overrides Sub OnHandleCreated(E As EventArgs)
        MyBase.OnHandleCreated(E)
        RefreshHeaders()
    End Sub

    Protected Overrides Sub OnResize(E As EventArgs)
        MyBase.OnResize(E)
        RefreshHeaders()
    End Sub

    Protected Overrides Sub OnFontChanged(E As EventArgs)
        MyBase.OnFontChanged(E)
        RefreshHeaders()
    End Sub

    Protected Overrides Sub OnDpiChangedAfterParent(E As EventArgs)
        MyBase.OnDpiChangedAfterParent(E)
        RefreshHeaders()
    End Sub

    Protected Overrides Sub OnEnabledChanged(E As EventArgs)
        MyBase.OnEnabledChanged(E)
        Invalidate()
    End Sub

    Protected Overrides Sub OnForeColorChanged(E As EventArgs)
        MyBase.OnForeColorChanged(E)
        Invalidate()
    End Sub

    Protected Overrides Sub OnGotFocus(E As EventArgs)
        MyBase.OnGotFocus(E)
        Invalidate()
    End Sub

    Protected Overrides Sub OnLostFocus(E As EventArgs)
        MyBase.OnLostFocus(E)
        Invalidate()
    End Sub
End Class
