Imports System.Drawing
Imports System.Windows.Forms

Partial Public Class TextBoxActionPanel
    Private Sub RequestAutomaticShow()
        If _ShowDelay = 0 OrElse (_Popup IsNot Nothing AndAlso _Popup.Visible) Then
            ShowPanel()
            Return
        End If
        If Not CanShowPanel() Then Return
        If _ShowTimer Is Nothing Then
            _ShowTimer = New System.Windows.Forms.Timer()
            AddHandler _ShowTimer.Tick, AddressOf ShowTimer_Tick
        End If
        ' Refreshing actions while typing must not restart the focus delay.
        If _ShowTimer.Enabled Then Return
        _ShowTimer.Interval = _ShowDelay
        _ShowTimer.Start()
    End Sub

    Private Sub ShowTimer_Tick(Sender As Object, E As EventArgs)
        _ShowTimer.Stop()
        If _ShowOnFocus AndAlso _TargetControl IsNot Nothing AndAlso _TargetControl.Focused Then ShowPanel()
    End Sub

    ''' <summary>
    ''' Displays the panel when the component, target, owner form, and at least one visible action are available.
    ''' </summary>
    ''' <remarks>The method does not move keyboard focus away from the target control.</remarks>
    Public Sub ShowPanel()
        _ShowTimer?.Stop()
        If Not CanShowPanel() Then
            HidePanel()
            Return
        End If
        EnsurePopup()
        RebuildPopup()
        If Not _Popup.HasActions Then
            HidePanel()
            Return
        End If
        RepositionPanel()
        If _Popup.Visible Then Return
        _OwnerForm = _TargetControl.FindForm()
        If _OwnerForm Is Nothing OrElse _OwnerForm.IsDisposed Then Return
        _Popup.Show(_OwnerForm)
        OnPanelShown()
    End Sub
    ''' <summary>
    ''' Hides the floating action panel without changing the target control or configured actions.
    ''' </summary>
    Public Sub HidePanel()
        _ShowTimer?.Stop()
        If _Popup Is Nothing OrElse Not _Popup.Visible Then Return
        _Popup.Hide()
        OnPanelHidden()
    End Sub
    ''' <summary>
    ''' Rebuilds the buttons and updates the popup position when it is currently visible.
    ''' </summary>
    Public Sub RefreshPanel()
        If IsInDesignMode Then Return
        If _Popup IsNot Nothing AndAlso _Popup.Visible Then
            If Not CanShowPanel() Then
                HidePanel()
                Return
            End If
            RebuildPopup()
            If Not _Popup.HasActions Then
                HidePanel()
                Return
            End If
            RepositionPanel()
        ElseIf _ShowOnFocus AndAlso _TargetControl IsNot Nothing AndAlso _TargetControl.Focused Then
            RequestAutomaticShow()
        End If
    End Sub
    ''' <summary>
    ''' Executes the first enabled action whose key matches the specified value without regard to case.
    ''' </summary>
    ''' <param name="Key">The action key to execute.</param>
    ''' <returns><see langword="True"/> when an enabled matching action was executed; otherwise, <see langword="False"/>.</returns>
    ''' <remarks>An action can be executed by key even when its button is not visible.</remarks>
    Public Function PerformAction(Key As String) As Boolean
        Dim Action As TextBoxAction = _Actions.FindByKey(Key)
        If Action Is Nothing OrElse Not _Enabled OrElse Not Action.Enabled OrElse _TargetControl Is Nothing OrElse _TargetControl.IsDisposed Then Return False
        ExecuteAction(Action)
        Return True
    End Function
    Private Function CanShowPanel() As Boolean
        If IsInDesignMode OrElse Not _Enabled OrElse _TargetControl Is Nothing OrElse _TargetControl.IsDisposed OrElse Not _TargetControl.IsHandleCreated OrElse Not _TargetControl.Visible OrElse Not _TargetControl.Enabled Then Return False
        Dim Owner As Form = _TargetControl.FindForm()
        If Owner Is Nothing OrElse Owner.IsDisposed OrElse Not Owner.Visible Then Return False
        Return True
    End Function
    Private Sub EnsurePopup()
        If _Popup IsNot Nothing AndAlso Not _Popup.IsDisposed Then Return
        _Popup = New TextBoxActionPopup()
        AddHandler _Popup.ActionClick, AddressOf Popup_ActionClick
    End Sub
    Private _LayoutDpi As Integer = 96

    Private Sub RebuildPopup(Optional UseBaseSize As Boolean = False)
        EnsurePopup()
        _LayoutDpi = If(_ScaleWithDpi AndAlso Not UseBaseSize, _TargetControl.DeviceDpi, 96)
        _Popup.AutoScaleMode = If(_ScaleWithDpi, AutoScaleMode.None, AutoScaleMode.Dpi)
        _Popup.IconSize = Pixels(_IconSize)
        _Popup.BackgroundSource = If(_ButtonBackColor.A = 0, _TargetControl.Parent, Nothing)
        _Popup.Rebuild(_Actions, Pixels(_ButtonSize), Pixels(_ButtonSpacing), Pixels(_PanelPadding), _TransparentBackground, _ShowBorder, _PanelBackColor, _BorderColor, _ButtonBackColor, _ButtonHoverBackColor, _ButtonPressedBackColor)
    End Sub
    Private Function Pixels(Value As Integer) As Integer
        If Value = 0 Then Return 0
        Return Math.Max(1, CInt(Math.Round(Value * _LayoutDpi / 96.0, MidpointRounding.AwayFromZero)))
    End Function
    Private Sub RepositionPanel()
        If _Popup Is Nothing OrElse _Popup.IsDisposed OrElse Not _Popup.HasActions OrElse _TargetControl Is Nothing OrElse _TargetControl.IsDisposed OrElse Not _TargetControl.IsHandleCreated Then Return
        Dim TargetBounds As Rectangle = GetTargetScreenBounds()
        Dim WorkingArea As Rectangle = Screen.FromRectangle(TargetBounds).WorkingArea
        Dim PreferredX As Integer = TargetBounds.Right - _Popup.Width
        Dim Offset = Pixels(_PanelOffset)
        Dim AboveY As Integer = TargetBounds.Top - _Popup.Height - Offset
        Dim BelowY As Integer = TargetBounds.Bottom + Offset
        Dim PreferredY As Integer
        Select Case _Placement
            Case TextBoxActionPanelPlacement.Above
                PreferredY = AboveY
            Case TextBoxActionPanelPlacement.Below
                PreferredY = BelowY
            Case Else
                PreferredY = If(AboveY >= WorkingArea.Top, AboveY, BelowY)
                If _AvoidOverlap AndAlso _TargetControl.Parent IsNot Nothing Then
                    Dim Container = _TargetControl.Parent
                    Dim Area = Rectangle.Intersect(WorkingArea, Container.RectangleToScreen(Container.ClientRectangle))
                    Dim Obstacles As New List(Of Rectangle)
                    For Each Sibling As Control In Container.Controls
                        If Sibling Is _TargetControl OrElse Not Sibling.Visible Then Continue For
                        Dim Bounds = Sibling.Bounds
                        ' Fixed-width labels often occupy the entire row but only draw text at the left.
                        Dim Caption = TryCast(Sibling, Label)
                        If Caption IsNot Nothing AndAlso Not Caption.AutoSize AndAlso Caption.Image Is Nothing AndAlso
                           Caption.RightToLeft <> RightToLeft.Yes AndAlso Caption.TextAlign = ContentAlignment.TopLeft Then
                            Bounds.Width = Math.Min(Bounds.Width, Caption.GetPreferredSize(Size.Empty).Width)
                        End If
                        Obstacles.Add(Container.RectangleToScreen(Bounds))
                    Next
                    Dim Position = FindFreePosition(TargetBounds, _Popup.Size, Area, Obstacles, Offset)
                    ' Fixed layouts may keep their original row spacing on a high-DPI monitor.
                    If Not Position.HasValue AndAlso _LayoutDpi > 96 Then
                        RebuildPopup(UseBaseSize:=True)
                        Offset = _PanelOffset
                        PreferredX = TargetBounds.Right - _Popup.Width
                        AboveY = TargetBounds.Top - _Popup.Height - Offset
                        PreferredY = If(AboveY >= WorkingArea.Top, AboveY, TargetBounds.Bottom + Offset)
                        Position = FindFreePosition(TargetBounds, _Popup.Size, Area, Obstacles, Offset)
                    End If
                    If Position.HasValue Then
                        PreferredX = Position.Value.X
                        PreferredY = Position.Value.Y
                    End If
                End If
        End Select
        Dim MaximumX As Integer = Math.Max(WorkingArea.Left, WorkingArea.Right - _Popup.Width)
        Dim MaximumY As Integer = Math.Max(WorkingArea.Top, WorkingArea.Bottom - _Popup.Height)
        Dim X As Integer = Math.Max(WorkingArea.Left, Math.Min(PreferredX, MaximumX))
        Dim Y As Integer = Math.Max(WorkingArea.Top, Math.Min(PreferredY, MaximumY))
        _Popup.Location = New Point(X, Y)
        If _Popup.BackgroundSource IsNot Nothing Then _Popup.Invalidate(True)
    End Sub

    Private Shared Function FindFreePosition(Target As Rectangle, Panel As Size, Area As Rectangle,
                                             Obstacles As List(Of Rectangle), Gap As Integer) As Point?
        If Area.Width < Panel.Width OrElse Area.Height < Panel.Height Then Return Nothing
        Dim PreferredX = Target.Right - Panel.Width
        Dim Best As Point? = Nothing
        Dim BestOverlap = -1
        Dim BestDistance = Integer.MaxValue
        For Each Y In {Target.Top - Panel.Height - Gap, Target.Bottom + Gap}
            If Y < Area.Top OrElse Y + Panel.Height > Area.Bottom Then Continue For
            Dim Candidates As New List(Of Integer) From {Math.Max(Area.Left, Math.Min(PreferredX, Area.Right - Panel.Width))}
            For Each Obstacle In Obstacles
                If Obstacle.Bottom <= Y OrElse Obstacle.Top >= Y + Panel.Height Then Continue For
                Candidates.Add(Obstacle.Left - Gap - Panel.Width)
                Candidates.Add(Obstacle.Right + Gap)
            Next
            For Each X In Candidates
                Dim Bounds As New Rectangle(X, Y, Panel.Width, Panel.Height)
                If Not Area.Contains(Bounds) OrElse Obstacles.Exists(Function(Item) Item.IntersectsWith(Bounds)) Then Continue For
                ' Keep the panel over its own field before considering alignment with the right edge.
                Dim Overlap = Math.Max(0, Math.Min(Target.Right, Bounds.Right) - Math.Max(Target.Left, Bounds.Left))
                Dim Distance = If(Overlap = 0, Math.Max(Target.Left - Bounds.Right, Bounds.Left - Target.Right) + 1,
                                  Math.Abs(X - PreferredX))
                If Distance = 0 Then Return Bounds.Location
                If Overlap > BestOverlap OrElse (Overlap = BestOverlap AndAlso Distance < BestDistance) Then
                    BestOverlap = Overlap
                    BestDistance = Distance
                    Best = Bounds.Location
                End If
            Next
        Next
        Return Best
    End Function
    Private Function GetTargetScreenBounds() As Rectangle
        If _TargetControl.Parent IsNot Nothing Then Return _TargetControl.Parent.RectangleToScreen(_TargetControl.Bounds)
        Return _TargetControl.RectangleToScreen(_TargetControl.ClientRectangle)
    End Function
    Private Sub Popup_ActionClick(Sender As Object, E As TextBoxActionPopupEventArgs)
        ExecuteAction(E.Action)
    End Sub
End Class
