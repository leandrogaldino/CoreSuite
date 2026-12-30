Imports System.ComponentModel
Imports System.Drawing
Imports System.Windows.Forms

Partial Public Class EmailBox
    Protected Overrides ReadOnly Property DefaultSize As Size
        Get
            Return New Size(320, 30)
        End Get
    End Property

    Protected Overrides ReadOnly Property DefaultPadding As Padding
        Get
            Return New Padding(4)
        End Get
    End Property

    Private _AutoHeight As Boolean = True
    <Category("Layout"), DefaultValue(True), Description("Fits all rows within the size constraints.")>
    Public Property AutoHeight As Boolean
        Get
            Return _AutoHeight
        End Get
        Set(value As Boolean)
            If _AutoHeight = value Then Return
            _AutoHeight = value
            Arrange()
        End Set
    End Property

    Private _BorderColor As Color = SystemColors.WindowFrame
    <Category("Appearance"), DefaultValue(GetType(Color), "WindowFrame"), Description("Normal outline color.")>
    Public Property BorderColor As Color
        Get
            Return _BorderColor
        End Get
        Set(value As Color)
            If _BorderColor = value Then Return
            _BorderColor = value
            Invalidate(True)
        End Set
    End Property

    Private _FocusedBorderColor As Color = SystemColors.Highlight
    <Category("Appearance"), DefaultValue(GetType(Color), "Highlight"), Description("Outline color while focused.")>
    Public Property FocusedBorderColor As Color
        Get
            Return _FocusedBorderColor
        End Get
        Set(value As Color)
            If _FocusedBorderColor = value Then Return
            _FocusedBorderColor = value
            Invalidate(True)
        End Set
    End Property

    Private _BorderRadius As Integer = 0
    <Category("Layout"), DefaultValue(0), Description("Corner radius of the control.")>
    Public Property BorderRadius As Integer
        Get
            Return _BorderRadius
        End Get
        Set(value As Integer)
            If value < 0 Then Throw New ArgumentOutOfRangeException(NameOf(value))
            If _BorderRadius = value Then Return
            _BorderRadius = value
            Arrange()
        End Set
    End Property

    Private _TokenBackColor As Color = Color.AliceBlue
    <Category("Appearance"), DefaultValue(GetType(Color), "AliceBlue"), Description("Recipient background.")>
    Public Property TokenBackColor As Color
        Get
            Return _TokenBackColor
        End Get
        Set(value As Color)
            If _TokenBackColor = value Then Return
            _TokenBackColor = value
            Invalidate(True)
        End Set
    End Property

    Private _TokenForeColor As Color = Color.MidnightBlue
    <Category("Appearance"), DefaultValue(GetType(Color), "MidnightBlue"), Description("Recipient text color.")>
    Public Property TokenForeColor As Color
        Get
            Return _TokenForeColor
        End Get
        Set(value As Color)
            If _TokenForeColor = value Then Return
            _TokenForeColor = value
            Invalidate(True)
        End Set
    End Property

    Private _TokenBorderColor As Color = Color.LightSteelBlue
    <Category("Appearance"), DefaultValue(GetType(Color), "LightSteelBlue"), Description("Recipient outline.")>
    Public Property TokenBorderColor As Color
        Get
            Return _TokenBorderColor
        End Get
        Set(value As Color)
            If _TokenBorderColor = value Then Return
            _TokenBorderColor = value
            Invalidate(True)
        End Set
    End Property

    Private _TokenBorderRadius As Integer = 4
    <Category("Layout"), DefaultValue(4), Description("Recipient corner radius.")>
    Public Property TokenBorderRadius As Integer
        Get
            Return _TokenBorderRadius
        End Get
        Set(value As Integer)
            If value < 0 Then Throw New ArgumentOutOfRangeException(NameOf(value))
            If _TokenBorderRadius = value Then Return
            _TokenBorderRadius = value
            Arrange()
        End Set
    End Property

    Private _TokenSelectedBackColor As Color = SystemColors.Highlight
    <Category("Appearance"), DefaultValue(GetType(Color), "Highlight"), Description("Selected recipient background.")>
    Public Property TokenSelectedBackColor As Color
        Get
            Return _TokenSelectedBackColor
        End Get
        Set(value As Color)
            If _TokenSelectedBackColor = value Then Return
            _TokenSelectedBackColor = value
            Invalidate(True)
        End Set
    End Property

    Private _TokenSelectedForeColor As Color = SystemColors.HighlightText
    <Category("Appearance"), DefaultValue(GetType(Color), "HighlightText"), Description("Selected recipient text.")>
    Public Property TokenSelectedForeColor As Color
        Get
            Return _TokenSelectedForeColor
        End Get
        Set(value As Color)
            If _TokenSelectedForeColor = value Then Return
            _TokenSelectedForeColor = value
            Invalidate(True)
        End Set
    End Property

    Private _TokenPadding As Padding = New Padding(5, 3, 5, 3)
    <Category("Layout"), DefaultValue(GetType(Padding), "5, 3, 5, 3"), Description("Space inside each recipient.")>
    Public Property TokenPadding As Padding
        Get
            Return _TokenPadding
        End Get
        Set(value As Padding)
            If Math.Min(Math.Min(value.Left, value.Right), Math.Min(value.Top, value.Bottom)) < 0 Then Throw New ArgumentOutOfRangeException(NameOf(value))
            If _TokenPadding = value Then Return
            _TokenPadding = value
            Arrange()
        End Set
    End Property

    Private _TokenSpacing As Integer = 5
    <Category("Layout"), DefaultValue(5), Description("Space between recipients and rows.")>
    Public Property TokenSpacing As Integer
        Get
            Return _TokenSpacing
        End Get
        Set(value As Integer)
            If value < 0 Then Throw New ArgumentOutOfRangeException(NameOf(value))
            If _TokenSpacing = value Then Return
            _TokenSpacing = value
            Arrange()
        End Set
    End Property

    Private _PlaceholderText As String = ""
    <Category("Appearance"), DefaultValue(""), Description("Hint shown when empty.")>
    Public Property PlaceholderText As String
        Get
            Return _PlaceholderText
        End Get
        Set(value As String)
            value = If(value, "")
            If _PlaceholderText = value Then Return
            _PlaceholderText = value
            Invalidate(True)
        End Set
    End Property

    Private _PlaceholderForeColor As Color = SystemColors.GrayText
    <Category("Appearance"), DefaultValue(GetType(Color), "GrayText"), Description("Hint color.")>
    Public Property PlaceholderForeColor As Color
        Get
            Return _PlaceholderForeColor
        End Get
        Set(value As Color)
            If _PlaceholderForeColor = value Then Return
            _PlaceholderForeColor = value
            Invalidate(True)
        End Set
    End Property

    Private _InvalidEmailForeColor As Color = Color.Firebrick
    <Category("Appearance"), DefaultValue(GetType(Color), "Firebrick"), Description("Rejected input color.")>
    Public Property InvalidEmailForeColor As Color
        Get
            Return _InvalidEmailForeColor
        End Get
        Set(value As Color)
            If _InvalidEmailForeColor = value Then Return
            _InvalidEmailForeColor = value
            Arrange()
        End Set
    End Property
End Class
