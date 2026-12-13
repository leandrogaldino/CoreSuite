Imports System.Collections
Imports System.Collections.Generic
Imports System.ComponentModel
Imports System.ComponentModel.Design
Imports System.Drawing
Imports System.Windows.Forms
Imports System.Windows.Forms.Design

''' <summary>Supports page creation, removal, ordering and selection in the classic WinForms Designer.</summary>
Public Class CTabControlDesigner
    Inherits ParentControlDesigner

    Private _SelectionService As ISelectionService
    Private _Verbs As DesignerVerbCollection

    Private ReadOnly Property Tabs As CTabControl
        Get
            Return DirectCast(Control, CTabControl)
        End Get
    End Property

    Public Overrides Sub Initialize(Component As IComponent)
        MyBase.Initialize(Component)
        _SelectionService = TryCast(GetService(GetType(ISelectionService)), ISelectionService)
        If _SelectionService IsNot Nothing Then AddHandler _SelectionService.SelectionChanged, AddressOf OnDesignerSelectionChanged
    End Sub

    Public Overrides Sub InitializeNewComponent(DefaultValues As IDictionary)
        MyBase.InitializeNewComponent(DefaultValues)
        If Tabs.TabCount = 0 Then
            AddPage(False)
            AddPage(False)
            Tabs.SelectedIndex = 0
        End If
    End Sub

    Public Overrides Function CanParent(Control As Control) As Boolean
        Return TypeOf Control Is CTabPage AndAlso MyBase.CanParent(Control)
    End Function

    Public Overrides Function CanParent(ControlDesigner As ControlDesigner) As Boolean
        Return ControlDesigner IsNot Nothing AndAlso TypeOf ControlDesigner.Control Is CTabPage AndAlso MyBase.CanParent(ControlDesigner)
    End Function

    Protected Overrides Function GetHitTest(Point As Point) As Boolean
        Return Tabs.IsHeaderPoint(Tabs.PointToClient(Point)) OrElse MyBase.GetHitTest(Point)
    End Function

    Public Overrides ReadOnly Property AssociatedComponents As ICollection
        Get
            Return Tabs.Controls
        End Get
    End Property

    Public Overrides ReadOnly Property Verbs As DesignerVerbCollection
        Get
            If _Verbs Is Nothing Then
                _Verbs = New DesignerVerbCollection From {
                    New DesignerVerb("Add tab page", AddressOf AddPageVerb),
                    New DesignerVerb("Remove selected tab page", AddressOf RemovePageVerb),
                    New DesignerVerb("Move selected page left", AddressOf MoveLeftVerb),
                    New DesignerVerb("Move selected page right", AddressOf MoveRightVerb)
                }
            End If
            Dim Index = Tabs.SelectedIndex
            _Verbs(1).Enabled = Index >= 0
            _Verbs(2).Enabled = Index > 0
            _Verbs(3).Enabled = Index >= 0 AndAlso Index < Tabs.TabCount - 1
            Return _Verbs
        End Get
    End Property

    Private Sub OnDesignerSelectionChanged(Sender As Object, E As EventArgs)
        If _SelectionService Is Nothing OrElse Tabs.IsDisposed Then Return
        Dim Selected = TryCast(_SelectionService.PrimarySelection, Control)
        While Selected IsNot Nothing AndAlso Selected IsNot Tabs
            Dim Page = TryCast(Selected, CTabPage)
            If Page IsNot Nothing AndAlso Page.Parent Is Tabs Then
                Tabs.SelectPageCore(Page, True)
                Exit While
            End If
            Selected = Selected.Parent
        End While
    End Sub

    Private Sub AddPageVerb(Sender As Object, E As EventArgs)
        AddPage(True)
    End Sub

    Private Sub AddPage(SelectNewPage As Boolean)
        Dim Host = TryCast(GetService(GetType(IDesignerHost)), IDesignerHost)
        If Host Is Nothing Then Return
        Dim Changes = TryCast(GetService(GetType(IComponentChangeService)), IComponentChangeService)
        Dim Member = TypeDescriptor.GetProperties(Tabs)("Controls")
        Using Transaction = Host.CreateTransaction("Add tab page")
            If Changes IsNot Nothing Then Changes.OnComponentChanging(Tabs, Member)
            Dim Page = DirectCast(Host.CreateComponent(GetType(CTabPage)), CTabPage)
            TypeDescriptor.GetProperties(Page)("Text").SetValue(Page, Page.Site.Name)
            Tabs.TabPages.Add(Page)
            If SelectNewPage Then
                Tabs.SelectPageCore(Page, True)
                If _SelectionService IsNot Nothing Then _SelectionService.SetSelectedComponents(New Object() {Page}, SelectionTypes.Replace)
            End If
            If Changes IsNot Nothing Then Changes.OnComponentChanged(Tabs, Member, Nothing, Nothing)
            Transaction.Commit()
        End Using
    End Sub

    Private Sub RemovePageVerb(Sender As Object, E As EventArgs)
        Dim Page = Tabs.SelectedTab
        Dim Host = TryCast(GetService(GetType(IDesignerHost)), IDesignerHost)
        If Page Is Nothing OrElse Host Is Nothing Then Return
        Dim Changes = TryCast(GetService(GetType(IComponentChangeService)), IComponentChangeService)
        Dim Member = TypeDescriptor.GetProperties(Tabs)("Controls")
        Using Transaction = Host.CreateTransaction("Remove tab page")
            If Changes IsNot Nothing Then Changes.OnComponentChanging(Tabs, Member)
            DestroyPageTree(Host, Page)
            If Changes IsNot Nothing Then Changes.OnComponentChanged(Tabs, Member, Nothing, Nothing)
            If _SelectionService IsNot Nothing Then _SelectionService.SetSelectedComponents(New Object() {Tabs}, SelectionTypes.Replace)
            Transaction.Commit()
        End Using
    End Sub

    Private Shared Sub DestroyPageTree(Host As IDesignerHost, Item As Control)
        ' Destroy sited descendants through the host so undo and the designer container stay consistent.
        Dim Children As New List(Of Control)()
        For Each Child As Control In Item.Controls
            Children.Add(Child)
        Next
        For Each Child As Control In Children
            If Child.Site IsNot Nothing AndAlso Child.Site.Container Is Host.Container Then DestroyPageTree(Host, Child)
        Next
        Host.DestroyComponent(Item)
    End Sub

    Private Sub MoveLeftVerb(Sender As Object, E As EventArgs)
        MovePage(-1)
    End Sub

    Private Sub MoveRightVerb(Sender As Object, E As EventArgs)
        MovePage(1)
    End Sub

    Private Sub MovePage(Direction As Integer)
        Dim Page = Tabs.SelectedTab
        Dim Target = Tabs.SelectedIndex + Direction
        If Page Is Nothing OrElse Target < 0 OrElse Target >= Tabs.TabCount Then Return
        Dim Host = TryCast(GetService(GetType(IDesignerHost)), IDesignerHost)
        If Host Is Nothing Then Return
        Dim Changes = TryCast(GetService(GetType(IComponentChangeService)), IComponentChangeService)
        Dim Member = TypeDescriptor.GetProperties(Tabs)("Controls")
        Using Transaction = Host.CreateTransaction("Reorder tab pages")
            If Changes IsNot Nothing Then Changes.OnComponentChanging(Tabs, Member)
            Tabs.Controls.SetChildIndex(Page, Target)
            If Changes IsNot Nothing Then Changes.OnComponentChanged(Tabs, Member, Nothing, Nothing)
            Transaction.Commit()
        End Using
    End Sub

    Protected Overrides Sub Dispose(Disposing As Boolean)
        If Disposing AndAlso _SelectionService IsNot Nothing Then
            RemoveHandler _SelectionService.SelectionChanged, AddressOf OnDesignerSelectionChanged
            _SelectionService = Nothing
        End If
        MyBase.Dispose(Disposing)
    End Sub
End Class
