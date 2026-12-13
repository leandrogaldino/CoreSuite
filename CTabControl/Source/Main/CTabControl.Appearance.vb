Imports System.ComponentModel
Imports System.Drawing
Imports System.Windows.Forms

Partial Public Class CTabControl

    Private _ShowPageBorder As Boolean = False
    Private _ShowHeaderSeparator As Boolean = True
    Private _HeaderStyle As CTabHeaderStyle = CTabHeaderStyle.Underline
    Private _HeaderBackColor As Color = Color.White
    Private _TabBackColor As Color = Color.Empty
    Private _TabForeColor As Color = Color.Empty
    Private _SelectedTabBackColor As Color = Color.Empty
    Private _SelectedTabForeColor As Color = Color.Empty
    Private _HotTabBackColor As Color = Color.FromArgb(243, 246, 249)
    Private _HotTabForeColor As Color = Color.Empty
    Private _AccentColor As Color = Color.FromArgb(0, 120, 212)
    Private _PageBorderColor As Color = Color.Gainsboro
    Private _HeaderSeparatorColor As Color = Color.Gainsboro
    Private _HeaderHeight As Integer = 34
    Private _TabHorizontalPadding As Integer = 14
    Private _TabSpacing As Integer = 4
    Private _IndicatorThickness As Integer = 3
    Private _CornerRadius As Integer = 6
    Private _SelectedTabFont As Font

    <Category("Appearance"), DefaultValue(False), Description("Displays a border around the content area.")>
    Public Property ShowPageBorder As Boolean
        Get
            Return _ShowPageBorder
        End Get
        Set(Value As Boolean)
            If _ShowPageBorder = Value Then Return
            _ShowPageBorder = Value
            RefreshHeaders()
        End Set
    End Property

    <Category("Appearance"), DefaultValue(True), Description("Displays a thin line between headers and content.")>
    Public Property ShowHeaderSeparator As Boolean
        Get
            Return _ShowHeaderSeparator
        End Get
        Set(Value As Boolean)
            If _ShowHeaderSeparator = Value Then Return
            _ShowHeaderSeparator = Value
            Invalidate()
        End Set
    End Property

    <Category("Appearance"), DefaultValue(CTabHeaderStyle.Underline), Description("Selected tab visual style.")>
    Public Property HeaderStyle As CTabHeaderStyle
        Get
            Return _HeaderStyle
        End Get
        Set(Value As CTabHeaderStyle)
            If Not [Enum].IsDefined(GetType(CTabHeaderStyle), Value) Then Throw New InvalidEnumArgumentException(NameOf(Value), CInt(Value), GetType(CTabHeaderStyle))
            If _HeaderStyle = Value Then Return
            _HeaderStyle = Value
            Invalidate()
        End Set
    End Property

    <Category("Appearance"), DefaultValue(GetType(Color), "White"), Description("Background of the entire header strip.")>
    Public Property HeaderBackColor As Color
        Get
            Return _HeaderBackColor
        End Get
        Set(Value As Color)
            If _HeaderBackColor = Value Then Return
            _HeaderBackColor = Value
            Invalidate()
        End Set
    End Property

    <Category("Appearance"), DefaultValue(GetType(Color), ""), Description("Background of inactive tabs. Empty uses the header background.")>
    Public Property TabBackColor As Color
        Get
            Return _TabBackColor
        End Get
        Set(Value As Color)
            If _TabBackColor = Value Then Return
            _TabBackColor = Value
            Invalidate()
        End Set
    End Property

    <Category("Appearance"), DefaultValue(GetType(Color), ""), Description("Text color of inactive tabs. Empty uses ForeColor.")>
    Public Property TabForeColor As Color
        Get
            Return _TabForeColor
        End Get
        Set(Value As Color)
            If _TabForeColor = Value Then Return
            _TabForeColor = Value
            Invalidate()
        End Set
    End Property

    <Category("Appearance"), DefaultValue(GetType(Color), ""), Description("Background of the selected tab. Empty uses the style default.")>
    Public Property SelectedTabBackColor As Color
        Get
            Return _SelectedTabBackColor
        End Get
        Set(Value As Color)
            If _SelectedTabBackColor = Value Then Return
            _SelectedTabBackColor = Value
            Invalidate()
        End Set
    End Property

    <Category("Appearance"), DefaultValue(GetType(Color), ""), Description("Selected tab text color. Empty uses AccentColor.")>
    Public Property SelectedTabForeColor As Color
        Get
            Return _SelectedTabForeColor
        End Get
        Set(Value As Color)
            If _SelectedTabForeColor = Value Then Return
            _SelectedTabForeColor = Value
            Invalidate()
        End Set
    End Property

    <Category("Appearance"), DefaultValue(GetType(Color), "243, 246, 249"), Description("Background of hovered tabs.")>
    Public Property HotTabBackColor As Color
        Get
            Return _HotTabBackColor
        End Get
        Set(Value As Color)
            If _HotTabBackColor = Value Then Return
            _HotTabBackColor = Value
            Invalidate()
        End Set
    End Property

    <Category("Appearance"), DefaultValue(GetType(Color), ""), Description("Text color of hovered tabs. Empty uses TabForeColor.")>
    Public Property HotTabForeColor As Color
        Get
            Return _HotTabForeColor
        End Get
        Set(Value As Color)
            If _HotTabForeColor = Value Then Return
            _HotTabForeColor = Value
            Invalidate()
        End Set
    End Property

    <Category("Appearance"), DefaultValue(GetType(Color), "0, 120, 212"), Description("Selection indicator and default selected text color.")>
    Public Property AccentColor As Color
        Get
            Return _AccentColor
        End Get
        Set(Value As Color)
            If _AccentColor = Value Then Return
            _AccentColor = Value
            Invalidate()
        End Set
    End Property

    <Category("Appearance"), DefaultValue(GetType(Color), "Gainsboro"), Description("Page border color.")>
    Public Property PageBorderColor As Color
        Get
            Return _PageBorderColor
        End Get
        Set(Value As Color)
            If _PageBorderColor = Value Then Return
            _PageBorderColor = Value
            Invalidate()
        End Set
    End Property

    <Category("Appearance"), DefaultValue(GetType(Color), "Gainsboro"), Description("Header separator color.")>
    Public Property HeaderSeparatorColor As Color
        Get
            Return _HeaderSeparatorColor
        End Get
        Set(Value As Color)
            If _HeaderSeparatorColor = Value Then Return
            _HeaderSeparatorColor = Value
            Invalidate()
        End Set
    End Property

    <Category("Appearance"), DefaultValue(34), Description("Minimum header height in logical pixels at 96 DPI.")>
    Public Property HeaderHeight As Integer
        Get
            Return _HeaderHeight
        End Get
        Set(Value As Integer)
            If Value < 16 OrElse Value > 512 Then Throw New ArgumentOutOfRangeException(NameOf(Value))
            If _HeaderHeight = Value Then Return
            _HeaderHeight = Value
            RefreshHeaders()
        End Set
    End Property

    <Category("Appearance"), DefaultValue(14), Description("Horizontal caption padding in logical pixels at 96 DPI.")>
    Public Property TabHorizontalPadding As Integer
        Get
            Return _TabHorizontalPadding
        End Get
        Set(Value As Integer)
            If Value < 0 OrElse Value > 128 Then Throw New ArgumentOutOfRangeException(NameOf(Value))
            If _TabHorizontalPadding = Value Then Return
            _TabHorizontalPadding = Value
            RefreshHeaders()
        End Set
    End Property

    <Category("Appearance"), DefaultValue(4), Description("Space between tabs in logical pixels at 96 DPI.")>
    Public Property TabSpacing As Integer
        Get
            Return _TabSpacing
        End Get
        Set(Value As Integer)
            If Value < 0 OrElse Value > 128 Then Throw New ArgumentOutOfRangeException(NameOf(Value))
            If _TabSpacing = Value Then Return
            _TabSpacing = Value
            RefreshHeaders()
        End Set
    End Property

    <Category("Appearance"), DefaultValue(3), Description("Selection indicator thickness in logical pixels at 96 DPI.")>
    Public Property IndicatorThickness As Integer
        Get
            Return _IndicatorThickness
        End Get
        Set(Value As Integer)
            If Value < 1 OrElse Value > 128 Then Throw New ArgumentOutOfRangeException(NameOf(Value))
            If _IndicatorThickness = Value Then Return
            _IndicatorThickness = Value
            Invalidate()
        End Set
    End Property

    <Category("Appearance"), DefaultValue(6), Description("Corner radius of rounded tabs in logical pixels at 96 DPI.")>
    Public Property CornerRadius As Integer
        Get
            Return _CornerRadius
        End Get
        Set(Value As Integer)
            If Value < 0 OrElse Value > 128 Then Throw New ArgumentOutOfRangeException(NameOf(Value))
            If _CornerRadius = Value Then Return
            _CornerRadius = Value
            Invalidate()
        End Set
    End Property

    <Category("Appearance"), Description("The selected tab font. Nothing uses the control Font with a bold style when available.")>
    Public Property SelectedTabFont As Font
        Get
            Return _SelectedTabFont
        End Get
        Set(Value As Font)
            If Object.Equals(_SelectedTabFont, Value) Then Return
            _SelectedTabFont = Value
            RefreshHeaders()
        End Set
    End Property

    Private Function ShouldSerializeSelectedTabFont() As Boolean
        Return _SelectedTabFont IsNot Nothing
    End Function

    Private Sub ResetSelectedTabFont()
        SelectedTabFont = Nothing
    End Sub

    Private Function CreateSelectedFont() As Font
        Dim Source = If(_SelectedTabFont, Font)
        If _SelectedTabFont IsNot Nothing Then Return DirectCast(Source.Clone(), Font)
        Try
            Return New Font(Source, Source.Style Or FontStyle.Bold)
        Catch Ex As ArgumentException
            Return DirectCast(Source.Clone(), Font)
        End Try
    End Function

    Private Shared Function ResolveColor(Value As Color, Fallback As Color) As Color
        Return If(Value.IsEmpty, Fallback, Value)
    End Function

End Class
