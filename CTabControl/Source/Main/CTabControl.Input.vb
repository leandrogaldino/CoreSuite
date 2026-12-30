Imports System.Drawing
Imports System.Windows.Forms

Partial Public Class CTabControl
    Private _HotIndex As Integer = -1
    Private _CurrentTip As String = String.Empty

    Friend Function IsHeaderPoint(Location As Point) As Boolean
        EnsureHeaderLayout()
        Return HitTestTab(Location) >= 0 OrElse _PreviousButton.Contains(Location) OrElse _NextButton.Contains(Location)
    End Function

    Private Function HitTestTab(Location As Point) As Integer
        EnsureHeaderLayout()
        If Not _Viewport.Contains(Location) Then Return -1
        For Index As Integer = 0 To TabCount - 1
            If GetTabRect(Index).Contains(Location) Then Return Index
        Next
        Return -1
    End Function

    Protected Overrides Sub OnMouseDown(E As MouseEventArgs)
        MyBase.OnMouseDown(E)
        If E.Button <> MouseButtons.Left OrElse Not Enabled Then Return
        EnsureHeaderLayout()
        If _PreviousButton.Contains(E.Location) Then
            ScrollHeaders(-1)
        ElseIf _NextButton.Contains(E.Location) Then
            ScrollHeaders(1)
        Else
            Dim Index = HitTestTab(E.Location)
            If Index < 0 Then Return
            If Not IsDesignEnvironment Then Focus()
            SelectPageCore(TabPages(Index), IsDesignEnvironment)
        End If
    End Sub

    Protected Overrides Sub OnMouseMove(E As MouseEventArgs)
        MyBase.OnMouseMove(E)
        UpdateHeaderHover(E.Location)
    End Sub

    Private Sub UpdateHeaderHover(Location As Point)
        Dim Index = HitTestTab(Location)
        If _HotIndex <> Index Then
            _HotIndex = Index
            Invalidate(HeaderBounds)
        End If
        Dim Tip As String = String.Empty
        If Index >= 0 AndAlso ShowToolTips AndAlso Not IsDesignEnvironment Then Tip = TabPages(Index).HeaderToolTipText
        If Tip <> _CurrentTip Then
            _CurrentTip = Tip
            _HeaderToolTip.SetToolTip(Me, Tip)
        End If
    End Sub

    Protected Overrides Sub OnMouseLeave(E As EventArgs)
        MyBase.OnMouseLeave(E)
        _HotIndex = -1
        _CurrentTip = String.Empty
        If _HeaderToolTip IsNot Nothing Then _HeaderToolTip.SetToolTip(Me, String.Empty)
        Invalidate(HeaderBounds)
    End Sub

    Protected Overrides Sub OnMouseWheel(E As MouseEventArgs)
        If HeaderBounds.Contains(E.Location) Then
            ScrollHeaders(If(E.Delta > 0, -1, 1))
            Dim Handled = TryCast(E, HandledMouseEventArgs)
            If Handled IsNot Nothing Then Handled.Handled = True
        Else
            MyBase.OnMouseWheel(E)
        End If
    End Sub

    Private Sub ScrollHeaders(Direction As Integer)
        EnsureHeaderLayout()
        Dim StepSize = Math.Max(ScalePixel(48), _Viewport.Width \ 2)
        _ScrollOffset = Math.Max(0, Math.Min(MaxScrollOffset, _ScrollOffset + Direction * StepSize))
        _HotIndex = -1
        _CurrentTip = String.Empty
        _HeaderToolTip.SetToolTip(Me, String.Empty)
        Invalidate(HeaderBounds)
    End Sub

    Protected Overrides Function ProcessCmdKey(ByRef Msg As Message, KeyData As Keys) As Boolean
        If Enabled AndAlso Not IsDesignEnvironment Then
            Select Case KeyData
                Case Keys.Control Or Keys.Tab, Keys.Control Or Keys.PageDown
                    If SelectRelative(1, True) Then Return True
                Case Keys.Control Or Keys.Shift Or Keys.Tab, Keys.Control Or Keys.PageUp
                    If SelectRelative(-1, True) Then Return True
            End Select
            If Focused Then
                Select Case KeyData
                    Case Keys.Left
                        If SelectRelative(-1, False) Then Return True
                    Case Keys.Right
                        If SelectRelative(1, False) Then Return True
                    Case Keys.Home
                        If SelectBoundary(False) Then Return True
                    Case Keys.End
                        If SelectBoundary(True) Then Return True
                End Select
            End If
        End If
        Return MyBase.ProcessCmdKey(Msg, KeyData)
    End Function

    Protected Overrides Function ProcessDialogKey(KeyData As Keys) As Boolean
        If Focused AndAlso Enabled AndAlso Not IsDesignEnvironment Then
            Select Case KeyData
                Case Keys.Left
                    If SelectRelative(-1, False) Then Return True
                Case Keys.Right
                    If SelectRelative(1, False) Then Return True
                Case Keys.Home
                    If SelectBoundary(False) Then Return True
                Case Keys.End
                    If SelectBoundary(True) Then Return True
            End Select
        End If
        Return MyBase.ProcessDialogKey(KeyData)
    End Function

    Private Function SelectRelative(Direction As Integer, Wrap As Boolean) As Boolean
        If TabCount = 0 Then Return False
        Dim Start = SelectedIndex
        If Start < 0 Then Start = If(Direction > 0, -1, TabCount)
        For Offset As Integer = 1 To TabCount
            Dim Index = Start + Direction * Offset
            If Wrap Then
                Index = (Index Mod TabCount + TabCount) Mod TabCount
            ElseIf Index < 0 OrElse Index >= TabCount Then
                Exit For
            End If
            If TabPages(Index).TabEnabled Then
                SelectPageCore(TabPages(Index), False)
                Return True
            End If
        Next
        Return False
    End Function

    Private Function SelectBoundary(Last As Boolean) As Boolean
        For Offset As Integer = 0 To TabCount - 1
            Dim Index = If(Last, TabCount - 1 - Offset, Offset)
            If TabPages(Index).TabEnabled Then
                SelectPageCore(TabPages(Index), False)
                Return True
            End If
        Next
        Return False
    End Function
End Class
