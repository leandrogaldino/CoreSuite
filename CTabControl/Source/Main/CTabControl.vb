Imports System.ComponentModel
Imports System.Drawing
Imports System.Windows.Forms

''' <summary>A managed, owner-painted tab container with independent page and header layout.</summary>
<Designer(GetType(CTabControlDesigner)), ToolboxItem(True), DefaultEvent("SelectedIndexChanged"), Description("A modern tab container with customizable headers.")>
Partial Public Class CTabControl
    Inherits Control
    Implements ISupportInitialize

    Private ReadOnly _Pages As CTabPageCollection
    Private _SelectedPage As CTabPage
    Private _LastSelectedIndex As Integer = -1
    Private _LayoutBusy As Boolean
    Private _Selecting As Boolean
    Private _Initializing As Boolean
    Private _ImageList As ImageList
    Private ReadOnly _HeaderToolTip As New ToolTip()

    Public Sub New()
        SetStyle(ControlStyles.UserPaint Or ControlStyles.AllPaintingInWmPaint Or
                 ControlStyles.OptimizedDoubleBuffer Or ControlStyles.ResizeRedraw Or
                 ControlStyles.Selectable, True)
        _Pages = New CTabPageCollection(Me)
        BackColor = Color.White
        ForeColor = Color.FromArgb(55, 65, 81)
        TabStop = True
        Size = DefaultSize
    End Sub

    Protected Overrides ReadOnly Property DefaultSize As Size
        Get
            Return New Size(400, 240)
        End Get
    End Property

    ''' <summary>The pages are serialized through Controls by the Windows Forms Designer.</summary>
    <Browsable(False), DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
    Public ReadOnly Property TabPages As CTabPageCollection
        Get
            Return _Pages
        End Get
    End Property

    <Browsable(False), DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
    Public ReadOnly Property TabCount As Integer
        Get
            Return Controls.Count
        End Get
    End Property

    <Browsable(False)>
    <DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
    Public Property SelectedIndex As Integer
        Get
            If _SelectedPage Is Nothing OrElse
           Not Controls.Contains(_SelectedPage) Then Return -1

            Return Controls.GetChildIndex(_SelectedPage)
        End Get
        Set(Value As Integer)
            If _Initializing Then Return

            If Value < -1 OrElse Value >= TabCount Then
                Throw New ArgumentOutOfRangeException(NameOf(Value))
            End If

            SelectPageCore(
            If(Value = -1, Nothing, TabPages(Value)),
            IsDesignEnvironment)
        End Set
    End Property

    <Browsable(False), DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
    Public Property SelectedTab As CTabPage
        Get
            Return _SelectedPage
        End Get
        Set(Value As CTabPage)
            If Value IsNot Nothing AndAlso Not Controls.Contains(Value) Then Throw New ArgumentException("The page does not belong to this control.", NameOf(Value))
            SelectPageCore(Value, IsDesignEnvironment)
        End Set
    End Property

    <Category("Appearance"), Description("Images displayed alongside tab captions.")>
    Public Property ImageList As ImageList
        Get
            Return _ImageList
        End Get
        Set(Value As ImageList)
            If _ImageList Is Value Then Return
            DetachImageList()
            _ImageList = Value
            If Value IsNot Nothing Then
                AddHandler Value.RecreateHandle, AddressOf OnImageListChanged
                AddHandler Value.Disposed, AddressOf OnImageListDisposed
            End If
            RefreshHeaders()
        End Set
    End Property

    Private Function ShouldSerializeImageList() As Boolean
        Return _ImageList IsNot Nothing
    End Function

    Private Sub ResetImageList()
        ImageList = Nothing
    End Sub

    <Category("Behavior"), DefaultValue(True)>
    Public Property ShowToolTips As Boolean = True

    ''' <summary>Occurs before a user or programmatic selection; may be cancelled.</summary>
    <Category("Behavior")>
    Public Event Selecting As EventHandler(Of CTabSelectingEventArgs)

    <Category("Behavior")>
    Public Event SelectedIndexChanged As EventHandler

    Public Sub SelectTab(Index As Integer)
        SelectedIndex = Index
    End Sub

    Public Sub SelectTab(Page As CTabPage)
        SelectedTab = Page
    End Sub

    Public Sub SelectTab(Name As String)
        Dim Page = TabPages(Name)
        If Page Is Nothing Then Throw New ArgumentException("No page has that name.", NameOf(Name))
        SelectedTab = Page
    End Sub

    Friend ReadOnly Property IsDesignEnvironment As Boolean
        Get
            Return DesignMode OrElse LicenseManager.UsageMode = LicenseUsageMode.Designtime
        End Get
    End Property

    Friend Function SelectPageCore(Page As CTabPage, Force As Boolean) As Boolean
        If _Selecting OrElse IsDisposed OrElse Disposing Then Return False
        If Page IsNot Nothing AndAlso Not Controls.Contains(Page) Then Return False
        If Page Is _SelectedPage Then Return True
        If Not Force AndAlso Page IsNot Nothing AndAlso Not Page.TabEnabled Then Return False
        _Selecting = True
        Try
            If Not Force Then
                Dim Args As New CTabSelectingEventArgs(_SelectedPage, Page)
                RaiseEvent Selecting(Me, Args)
                If Args.Cancel OrElse (Page IsNot Nothing AndAlso Not Controls.Contains(Page)) Then Return False
            End If
            If _SelectedPage IsNot Nothing AndAlso _SelectedPage.ContainsFocus AndAlso Not IsDesignEnvironment Then Focus()
            _SelectedPage = Page
            _LastSelectedIndex = SelectedIndex
            LayoutPages()
            EnsureSelectedVisible()
            Invalidate()
        Finally
            _Selecting = False
        End Try
        If Not _Initializing Then
            RaiseEvent SelectedIndexChanged(Me, EventArgs.Empty)
        End If
        Return True
    End Function

    Protected Overrides Function CreateControlsInstance() As Control.ControlCollection
        Return New PageControlCollection(Me)
    End Function

    Private NotInheritable Class PageControlCollection
        Inherits Control.ControlCollection

        Private ReadOnly _Owner As CTabControl

        Public Sub New(Owner As CTabControl)
            MyBase.New(Owner)
            _Owner = Owner
        End Sub

        Public Overrides Sub Add(Value As Control)
            If Value Is Nothing Then Return
            If Not TypeOf Value Is CTabPage Then Throw New ArgumentException("Add controls to a CTabPage, not directly to CTabControl.", NameOf(Value))
            MyBase.Add(Value)
        End Sub

        Public Overrides Sub SetChildIndex(Child As Control, NewIndex As Integer)
            MyBase.SetChildIndex(Child, NewIndex)
            _Owner.OnPagesReordered()
        End Sub
    End Class

    Private Sub OnPagesReordered()
        If _Pages Is Nothing OrElse Disposing OrElse IsDisposed Then Return
        Dim Index = SelectedIndex
        If Index <> _LastSelectedIndex Then
            _LastSelectedIndex = Index
            If Not _Initializing Then RaiseEvent SelectedIndexChanged(Me, EventArgs.Empty)
        End If
        RefreshHeaders()
    End Sub

    Protected Overrides Sub OnControlAdded(E As ControlEventArgs)
        MyBase.OnControlAdded(E)
        If _Pages Is Nothing OrElse Disposing Then Return
        _HeadersDirty = True
        Dim Page = DirectCast(E.Control, CTabPage)
        Page.Dock = DockStyle.None
        Page.Anchor = AnchorStyles.Top Or AnchorStyles.Left
        If _SelectedPage Is Nothing AndAlso Not _Initializing AndAlso (Page.TabEnabled OrElse IsDesignEnvironment) Then
            SelectPageCore(Page, True)
        End If
        LayoutPages()
        RefreshHeaders()
    End Sub

    Protected Overrides Sub OnControlRemoved(E As ControlEventArgs)
        MyBase.OnControlRemoved(E)
        If _Pages Is Nothing OrElse Disposing OrElse IsDisposed Then Return
        _HeadersDirty = True
        If E.Control Is _SelectedPage Then
            Dim Candidate As CTabPage = Nothing
            If TabCount > 0 Then
                Dim Start = Math.Max(0, Math.Min(_LastSelectedIndex, TabCount - 1))
                For Offset As Integer = 0 To TabCount - 1
                    Dim Page = TabPages((Start + Offset) Mod TabCount)
                    If Page.TabEnabled OrElse IsDesignEnvironment Then
                        Candidate = Page
                        Exit For
                    End If
                Next
            End If
            If Not SelectPageCore(Candidate, True) AndAlso _SelectedPage Is E.Control Then
                _SelectedPage = Nothing
                _LastSelectedIndex = -1
            End If
        End If
        OnPagesReordered()
        LayoutPages()
    End Sub

    Protected Overrides Sub OnLayout(E As LayoutEventArgs)
        MyBase.OnLayout(E)
        LayoutPages()
        If _Pages IsNot Nothing Then Invalidate()
    End Sub

    Private Sub LayoutPages()
        If _Pages Is Nothing OrElse _LayoutBusy OrElse Disposing OrElse IsDisposed Then Return
        _LayoutBusy = True
        Try
            Dim Area = PageBounds
            For Each Page As CTabPage In TabPages
                Page.Bounds = Area
                Page.Visible = Page Is _SelectedPage
            Next
        Finally
            _LayoutBusy = False
        End Try
    End Sub

    Private Sub OnImageListChanged(Sender As Object, E As EventArgs)
        RefreshHeaders()
    End Sub

    Private Sub OnImageListDisposed(Sender As Object, E As EventArgs)
        ImageList = Nothing
    End Sub

    Private Sub DetachImageList()
        If _ImageList Is Nothing Then Return
        RemoveHandler _ImageList.RecreateHandle, AddressOf OnImageListChanged
        RemoveHandler _ImageList.Disposed, AddressOf OnImageListDisposed
    End Sub

    Public Sub BeginInit() Implements ISupportInitialize.BeginInit
        If _Initializing Then Return
        _Initializing = True
        SuspendLayout()
    End Sub

    Public Sub EndInit() Implements ISupportInitialize.EndInit
        If Not _Initializing Then Return

        Try
            Dim Page As CTabPage = Nothing

            For Each Candidate As CTabPage In TabPages
                If Candidate.TabEnabled OrElse IsDesignEnvironment Then
                    Page = Candidate
                    Exit For
                End If
            Next

            SelectPageCore(Page, True)

        Finally
            _Initializing = False

            ResumeLayout(True)
            RefreshHeaders()
        End Try
    End Sub

    Protected Overrides Sub Dispose(Disposing As Boolean)
        If Disposing Then
            DetachImageList()
            _HeaderToolTip.Dispose()
        End If
        MyBase.Dispose(Disposing)
    End Sub
End Class
