Imports System.Drawing
Imports System.Windows.Forms


''' <summary>
''' Represents the non-selectable button used internally by a <see cref="TextBoxActionPanel"/> popup.
''' </summary>
Friend NotInheritable Class TextBoxActionButton
    Inherits NoFocusCueButton
    Private ReadOnly _Action As TextBoxAction
    Friend Property BackgroundSource As Control
    Friend Property IconSize As Integer
    Friend Event ActionClick As EventHandler
    ''' <summary>
    ''' Initializes a new button for the specified action.
    ''' </summary>
    ''' <param name="Action">The action represented by the button.</param>
    Public Sub New(Action As TextBoxAction)
        If Action Is Nothing Then Throw New ArgumentNullException("Action")
        _Action = Action
        SetStyle(ControlStyles.Selectable, False)
        SetStyle(ControlStyles.SupportsTransparentBackColor, True)
        TabStop = False
        Text = String.Empty
        Cursor = Cursors.Hand
        FlatStyle = FlatStyle.Flat
        UseVisualStyleBackColor = False
        ImageAlign = ContentAlignment.MiddleCenter
        TextImageRelation = TextImageRelation.Overlay
    End Sub
    Protected Overrides Sub OnPaint(E As PaintEventArgs)
        If IconSize = 0 AndAlso BackgroundSource Is Nothing Then
            MyBase.OnPaint(E)
            Return
        End If

        Dim G = E.Graphics
        Dim Hovered = Enabled AndAlso ClientRectangle.Contains(PointToClient(Control.MousePosition))
        If Hovered Then
            G.Clear(If(Capture, FlatAppearance.MouseDownBackColor, FlatAppearance.MouseOverBackColor))
        ElseIf BackgroundSource IsNot Nothing AndAlso Not BackgroundSource.IsDisposed Then
            ' Painting the underlying surface keeps the entire button clickable. Color-keyed pixels pass clicks through.
            Dim Origin = BackgroundSource.PointToClient(PointToScreen(Point.Empty))
            Dim State = G.Save()
            Try
                G.TranslateTransform(-Origin.X, -Origin.Y)
                Using Args As New PaintEventArgs(G, New Rectangle(Origin, ClientSize))
                    InvokePaintBackground(BackgroundSource, Args)
                End Using
            Finally
                G.Restore(State)
            End Try
        Else
            G.Clear(BackColor)
        End If

        Dim Source = Image
        If Source Is Nothing Then Return
        Dim Ratio = If(IconSize > 0, IconSize / CDbl(Math.Max(Source.Width, Source.Height)), 1.0)
        Dim W = Math.Max(1, CInt(Source.Width * Ratio))
        Dim H = Math.Max(1, CInt(Source.Height * Ratio))
        Dim X = (ClientSize.Width - W) \ 2
        Dim Y = (ClientSize.Height - H) \ 2
        If Enabled Then
            G.DrawImage(Source, New Rectangle(X, Y, W, H))
        ElseIf W = Source.Width AndAlso H = Source.Height Then
            ControlPaint.DrawImageDisabled(G, Source, X, Y, SystemColors.Control)
        Else
            Using Scaled As New Bitmap(Source, W, H)
                ControlPaint.DrawImageDisabled(G, Scaled, X, Y, SystemColors.Control)
            End Using
        End If
    End Sub

    ''' <summary>
    ''' Gets the action represented by this button.
    ''' </summary>
    ''' <value>The associated action.</value>
    Friend ReadOnly Property Action As TextBoxAction
        Get
            Return _Action
        End Get
    End Property
    ''' <summary>
    ''' Raises the internal action-click notification without selecting the button.
    ''' </summary>
    ''' <param name="E">The event data.</param>
    Protected Overrides Sub OnClick(E As EventArgs)
        MyBase.OnClick(E)
        RaiseEvent ActionClick(Me, EventArgs.Empty)
    End Sub
End Class
