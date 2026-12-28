Imports System.Drawing
Imports System.Windows.Forms

''' <summary>Default popup settings copied when a LookupBox is created.</summary>
Public NotInheritable Class LookupBoxAppearanceOptions
    Public ReadOnly Property Grid As New LookupBoxGridAppearanceOptions()
    Public ReadOnly Property Template As New LookupBoxTemplateAppearanceOptions()

    Private _BackColor As Color = Color.White
    Public Property BackColor As Color
        Get
            Return _BackColor
        End Get
        Set(value As Color)
            If value.IsEmpty OrElse value.A <> Byte.MaxValue Then Throw New ArgumentOutOfRangeException(NameOf(BackColor))
            _BackColor = value
        End Set
    End Property

    Public Property ForeColor As Color = SystemColors.ControlText
    Public Property BorderColor As Color = SystemColors.ControlDark
    Public Property SelectionBackColor As Color = SystemColors.Highlight
    Public Property SelectionForeColor As Color = SystemColors.HighlightText
    Public Property MessageBackColor As Color = Color.White
    Public Property MessageForeColor As Color = SystemColors.ControlText
End Class

''' <summary>Default Grid settings copied when a LookupBox is created.</summary>
Public NotInheritable Class LookupBoxGridAppearanceOptions
    Public Property HeaderBackColor As Color = SystemColors.Control
    Public Property HeaderForeColor As Color = SystemColors.ControlText
    Public Property HeadersBold As Boolean = False
    Public Property ShowVerticalLines As Boolean = True
    Public Property ShowHorizontalLines As Boolean = True
    Private _RowHeight As Integer = 0
    ''' <summary>Row height in pixels. Zero keeps the DataGridView default.</summary>
    Public Property RowHeight As Integer
        Get
            Return _RowHeight
        End Get
        Set(value As Integer)
            If value <> 0 AndAlso (value < 2 OrElse value > 65536) Then Throw New ArgumentOutOfRangeException(NameOf(RowHeight))
            _RowHeight = value
        End Set
    End Property

    Public Property CellPadding As Padding = Padding.Empty
    Public Property HoverBackColor As Color = Color.Empty
End Class

''' <summary>Default Template settings copied when a LookupBox is created.</summary>
Public NotInheritable Class LookupBoxTemplateAppearanceOptions
    Private _ItemHeight As Integer = 72
    Public Property ItemHeight As Integer
        Get
            Return _ItemHeight
        End Get
        Set(value As Integer)
            If value < 24 OrElse value > 2048 Then Throw New ArgumentOutOfRangeException(NameOf(ItemHeight))
            _ItemHeight = value
        End Set
    End Property

    Private _ItemSpacing As Integer = 2
    Public Property ItemSpacing As Integer
        Get
            Return _ItemSpacing
        End Get
        Set(value As Integer)
            If value < 0 OrElse value > 32 Then Throw New ArgumentOutOfRangeException(NameOf(ItemSpacing))
            _ItemSpacing = value
        End Set
    End Property
End Class
