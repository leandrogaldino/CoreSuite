Imports System.ComponentModel
Imports System.Drawing
Imports System.Windows.Forms

''' <summary>A designable container for the content of a modern tab.</summary>
<Designer(GetType(CTabPageDesigner)), ToolboxItem(False), DefaultProperty(NameOf(Text))>
Public Class CTabPage
    Inherits Panel
    Implements IValidationIndicatorHost

    Private ReadOnly _Indicators As New Dictionary(Of Object, Tuple(Of Icon, String))

    Private Sub SetValidationIndicator(Source As Object, Icon As Icon, Message As String) Implements IValidationIndicatorHost.SetValidationIndicator
        If Disposing OrElse IsDisposed Then Return
        If String.IsNullOrEmpty(Message) Then
            ClearValidationIndicator(Source)
            Return
        End If
        Dim Previous As Tuple(Of Icon, String) = Nothing
        If _Indicators.TryGetValue(Source, Previous) AndAlso Previous.Item1 Is Icon AndAlso Previous.Item2 = Message Then Return
        _Indicators(Source) = Tuple.Create(Icon, Message)
        NotifyHeaderChanged()
    End Sub

    Private Sub ClearValidationIndicator(Source As Object) Implements IValidationIndicatorHost.ClearValidationIndicator
        If _Indicators.Remove(Source) AndAlso Not Disposing AndAlso Not IsDisposed Then NotifyHeaderChanged()
    End Sub

    Friend ReadOnly Property ValidationIcon As Icon
        Get
            If _Indicators.Count = 0 Then Return Nothing
            Return _Indicators.Values.First().Item1
        End Get
    End Property

    Friend ReadOnly Property HeaderToolTipText As String
        Get
            If _Indicators.Count = 0 Then Return ToolTipText
            Dim Messages = _Indicators.Values.Select(Function(Entry) Entry.Item2).Distinct()
            Return If(ToolTipText.Length = 0, String.Empty, ToolTipText & Environment.NewLine) &
                String.Join(Environment.NewLine, Messages)
        End Get
    End Property

    Protected Overrides Sub Dispose(Disposing As Boolean)
        If Disposing Then _Indicators.Clear()
        MyBase.Dispose(Disposing)
    End Sub

    Private _ImageIndex As Integer = -1
    Private _ImageKey As String = String.Empty
    Private _ToolTipText As String = String.Empty
    Private _TabEnabled As Boolean = True
    Private _HeaderBackColor As Color = Color.Empty
    Private _HeaderForeColor As Color = Color.Empty
    Private _SelectedHeaderBackColor As Color = Color.Empty
    Private _SelectedHeaderForeColor As Color = Color.Empty

    Public Sub New()
        SetStyle(ControlStyles.OptimizedDoubleBuffer Or ControlStyles.ResizeRedraw, True)
        TabStop = False
        BackColor = Color.White
    End Sub

    Public Sub New(Text As String)
        Me.New()
        Me.Text = Text
    End Sub

    <Browsable(True), EditorBrowsable(EditorBrowsableState.Always), Category("Appearance"), DefaultValue(""), DesignerSerializationVisibility(DesignerSerializationVisibility.Visible), Localizable(True)>
    Public Overrides Property Text As String
        Get
            Return MyBase.Text
        End Get
        Set(Value As String)
            MyBase.Text = If(Value, String.Empty)
        End Set
    End Property

    <Category("Appearance"), DefaultValue(-1), Description("The index of the header image in the owner's ImageList.")>
    Public Property ImageIndex As Integer
        Get
            Return _ImageIndex
        End Get
        Set(Value As Integer)
            If Value < -1 Then Throw New ArgumentOutOfRangeException(NameOf(Value))
            If _ImageIndex = Value AndAlso _ImageKey.Length = 0 Then Return
            _ImageIndex = Value
            _ImageKey = String.Empty
            NotifyHeaderChanged()
        End Set
    End Property

    <Category("Appearance"), DefaultValue(""), Description("The key of the header image in the owner's ImageList.")>
    Public Property ImageKey As String
        Get
            Return _ImageKey
        End Get
        Set(Value As String)
            Value = If(Value, String.Empty)
            If _ImageKey = Value AndAlso _ImageIndex = -1 Then Return
            _ImageKey = Value
            _ImageIndex = -1
            NotifyHeaderChanged()
        End Set
    End Property

    <Category("Behavior"), DefaultValue(""), Localizable(True)>
    Public Property ToolTipText As String
        Get
            Return _ToolTipText
        End Get
        Set(Value As String)
            _ToolTipText = If(Value, String.Empty)
            NotifyHeaderChanged()
        End Set
    End Property

    <Category("Behavior"), DefaultValue(True), Description("Determines whether this page can be selected at runtime.")>
    Public Property TabEnabled As Boolean
        Get
            Return _TabEnabled
        End Get
        Set(Value As Boolean)
            If _TabEnabled = Value Then Return
            _TabEnabled = Value
            NotifyHeaderChanged()
        End Set
    End Property

    <Category("Appearance"), DefaultValue(GetType(Color), ""), Description("Overrides the normal header background for this page. Empty uses the owner setting.")>
    Public Property HeaderBackColor As Color
        Get
            Return _HeaderBackColor
        End Get
        Set(Value As Color)
            If _HeaderBackColor = Value Then Return
            _HeaderBackColor = Value
            NotifyHeaderChanged()
        End Set
    End Property

    <Category("Appearance"), DefaultValue(GetType(Color), ""), Description("Overrides the normal header text color for this page. Empty uses the owner setting.")>
    Public Property HeaderForeColor As Color
        Get
            Return _HeaderForeColor
        End Get
        Set(Value As Color)
            If _HeaderForeColor = Value Then Return
            _HeaderForeColor = Value
            NotifyHeaderChanged()
        End Set
    End Property

    <Category("Appearance"), DefaultValue(GetType(Color), ""), Description("Overrides the selected header background for this page. Empty uses the owner setting.")>
    Public Property SelectedHeaderBackColor As Color
        Get
            Return _SelectedHeaderBackColor
        End Get
        Set(Value As Color)
            If _SelectedHeaderBackColor = Value Then Return
            _SelectedHeaderBackColor = Value
            NotifyHeaderChanged()
        End Set
    End Property

    <Category("Appearance"), DefaultValue(GetType(Color), ""), Description("Overrides the selected header text color for this page. Empty uses the owner setting.")>
    Public Property SelectedHeaderForeColor As Color
        Get
            Return _SelectedHeaderForeColor
        End Get
        Set(Value As Color)
            If _SelectedHeaderForeColor = Value Then Return
            _SelectedHeaderForeColor = Value
            NotifyHeaderChanged()
        End Set
    End Property

    ' Visibility is controlled by the owner, not serialized per page.
    <Browsable(False), EditorBrowsable(EditorBrowsableState.Never), DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
    Public Shadows Property Visible As Boolean
        Get
            Return MyBase.Visible
        End Get
        Set(Value As Boolean)
            MyBase.Visible = Value
        End Set
    End Property

    Protected Overrides Sub OnTextChanged(E As EventArgs)
        MyBase.OnTextChanged(E)
        NotifyHeaderChanged()
    End Sub

    Private Sub NotifyHeaderChanged()
        Dim Owner As CTabControl = TryCast(Parent, CTabControl)
        If Owner IsNot Nothing Then Owner.RefreshHeaders()
    End Sub
End Class
