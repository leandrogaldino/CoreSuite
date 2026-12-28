Imports System.ComponentModel
Imports System.Drawing
Imports System.Windows.Forms

Partial Public Class LookupBox
    Private _GridShowHorizontalLines As Boolean = Appearance.Grid.ShowHorizontalLines

    <Category("LookupBox - Appearance"), DefaultValue(True)>
    <Description("Show horizontal lines between result rows.")>
    Public Property GridShowHorizontalLines As Boolean
        Get
            Return _GridShowHorizontalLines
        End Get
        Set(value As Boolean)
            _GridShowHorizontalLines = value
            RefreshDropDownAppearance()
        End Set
    End Property

    Private _GridRowHeight As Integer = Appearance.Grid.RowHeight

    <Category("LookupBox - Appearance"), DefaultValue(0)>
    <Description("Result row height in pixels. Zero uses the standard grid height.")>
    Public Property GridRowHeight As Integer
        Get
            Return _GridRowHeight
        End Get
        Set(value As Integer)
            If value <> 0 AndAlso (value < 2 OrElse value > 65536) Then Throw New ArgumentOutOfRangeException(NameOf(value))
            _GridRowHeight = value
            RefreshDropDownAppearance()
        End Set
    End Property

    Private _GridCellPadding As Padding = Appearance.Grid.CellPadding

    <Category("LookupBox - Appearance"), DefaultValue(GetType(Padding), "0, 0, 0, 0")>
    <Description("Space inside each result cell.")>
    Public Property GridCellPadding As Padding
        Get
            Return _GridCellPadding
        End Get
        Set(value As Padding)
            _GridCellPadding = value
            RefreshDropDownAppearance()
        End Set
    End Property

    Private _GridHoverBackColor As Color = Appearance.Grid.HoverBackColor

    <Category("LookupBox - Appearance"), DefaultValue(GetType(Color), "")>
    <Description("Background of the row under the pointer. Empty disables highlighting.")>
    Public Property GridHoverBackColor As Color
        Get
            Return _GridHoverBackColor
        End Get
        Set(value As Color)
            _GridHoverBackColor = value
            RefreshDropDownAppearance()
        End Set
    End Property

    Private Sub InitializeSelectionAppearance()
        _UnselectedBackColor = MyBase.BackColor
        _UnselectedForeColor = MyBase.ForeColor
        ApplySelectionAppearance()
    End Sub
    Private Sub ApplySelectionAppearance()
        If _UpdatingSelectionAppearance Then Return
        _UpdatingSelectionAppearance = True
        Try
            If HasSelection AndAlso HighlightSelectedItem Then
                MyBase.BackColor = SelectedItemBackColor
                MyBase.ForeColor = SelectedItemForeColor
            Else
                If Not _UnselectedBackColor.IsEmpty Then MyBase.BackColor = _UnselectedBackColor
                If Not _UnselectedForeColor.IsEmpty Then MyBase.ForeColor = _UnselectedForeColor
            End If
        Finally
            _UpdatingSelectionAppearance = False
        End Try
        UpdateActionButtonLayout()
    End Sub
End Class
