Imports System.ComponentModel
Imports System.Windows.Forms

Public Partial Class RecordNavigator
    Private _Position As Integer
    Private _Count As Integer

    ''' <summary>One-based position, or zero when there is no selection.</summary>
    <Browsable(False)>
    Public ReadOnly Property Position As Integer
        Get
            Return _Position
        End Get
    End Property

    <Browsable(False)>
    Public ReadOnly Property Count As Integer
        Get
            Return _Count
        End Get
    End Property

    <Browsable(False)>
    Public ReadOnly Property CanMoveFirst As Boolean
        Get
            Return Not IsDisposed AndAlso Not IsNavigating AndAlso Position > 1
        End Get
    End Property

    <Browsable(False)>
    Public ReadOnly Property CanMovePrevious As Boolean
        Get
            Return CanMoveFirst
        End Get
    End Property

    <Browsable(False)>
    Public ReadOnly Property CanMoveNext As Boolean
        Get
            Return Not IsDisposed AndAlso Not IsNavigating AndAlso Position < Count
        End Get
    End Property

    <Browsable(False)>
    Public ReadOnly Property CanMoveLast As Boolean
        Get
            Return CanMoveNext
        End Get
    End Property

    Protected MustOverride Sub ReadState(ByRef CurrentPosition As Integer, ByRef Total As Integer)
    Public MustOverride Sub ClearSelection()

    ''' <summary>Refreshes the position and commands after changes to the underlying records.</summary>
    Public Sub RefreshButtons()
        If IsDisposed Then Return
        Dim CurrentPosition As Integer = 0
        Dim Total As Integer = 0
        ReadState(CurrentPosition, Total)
        _Position = CurrentPosition
        _Count = Total
        If _PositionLabel IsNot Nothing AndAlso Not _PositionLabel.IsDisposed Then
            _PositionLabel.Text = String.Format(Localization.PositionFormat, Position, Count)
        End If
        UpdateButtonStates()
    End Sub

    Private Sub UpdateButtonStates()
        SetButtonEnabled(_FirstButton, CanMoveFirst)
        SetButtonEnabled(_PreviousButton, CanMovePrevious)
        SetButtonEnabled(_NextButton, CanMoveNext)
        SetButtonEnabled(_LastButton, CanMoveLast)
    End Sub

    Private Shared Sub SetButtonEnabled(Button As ToolStripButton, Enabled As Boolean)
        If Button IsNot Nothing AndAlso Not Button.IsDisposed Then Button.Enabled = Enabled
    End Sub

End Class
