Imports System.Collections
Imports System.Collections.Generic

''' <summary>Typed view over the owner's control collection.</summary>
Public NotInheritable Class CTabPageCollection
    Implements IEnumerable(Of CTabPage)

    Private ReadOnly _Owner As CTabControl

    Friend Sub New(Owner As CTabControl)
        _Owner = Owner
    End Sub

    Public ReadOnly Property Count As Integer
        Get
            Return _Owner.Controls.Count
        End Get
    End Property

    Default Public ReadOnly Property Item(Index As Integer) As CTabPage
        Get
            Return DirectCast(_Owner.Controls(Index), CTabPage)
        End Get
    End Property

    Default Public ReadOnly Property Item(Name As String) As CTabPage
        Get
            Return TryCast(_Owner.Controls(Name), CTabPage)
        End Get
    End Property

    Public Sub Add(Page As CTabPage)
        If Page Is Nothing Then Throw New ArgumentNullException(NameOf(Page))
        _Owner.Controls.Add(Page)
    End Sub

    Public Function Add(Text As String) As CTabPage
        Dim Page As New CTabPage(Text)
        Add(Page)
        Return Page
    End Function

    Public Sub AddRange(ParamArray Pages As CTabPage())
        If Pages Is Nothing Then Throw New ArgumentNullException(NameOf(Pages))
        _Owner.SuspendLayout()
        Try
            For Each Page As CTabPage In Pages
                Add(Page)
            Next
        Finally
            _Owner.ResumeLayout(True)
        End Try
    End Sub

    Public Sub Insert(Index As Integer, Page As CTabPage)
        If Index < 0 OrElse Index > Count Then Throw New ArgumentOutOfRangeException(NameOf(Index))
        If Contains(Page) Then Throw New ArgumentException("The page already belongs to this control.", NameOf(Page))
        Add(Page)
        _Owner.Controls.SetChildIndex(Page, Index)
    End Sub

    Public Sub Remove(Page As CTabPage)
        If Page IsNot Nothing Then _Owner.Controls.Remove(Page)
    End Sub

    Public Sub RemoveAt(Index As Integer)
        Remove(Me(Index))
    End Sub

    Public Sub Clear()
        _Owner.Controls.Clear()
    End Sub

    Public Function Contains(Page As CTabPage) As Boolean
        Return Page IsNot Nothing AndAlso _Owner.Controls.Contains(Page)
    End Function

    Public Function IndexOf(Page As CTabPage) As Integer
        If Not Contains(Page) Then Return -1
        Return _Owner.Controls.GetChildIndex(Page)
    End Function

    Public Function GetEnumerator() As IEnumerator(Of CTabPage) Implements IEnumerable(Of CTabPage).GetEnumerator
        Return EnumeratePages().GetEnumerator()
    End Function

    Private Iterator Function EnumeratePages() As IEnumerable(Of CTabPage)
        For Index As Integer = 0 To Count - 1
            Yield Me(Index)
        Next
    End Function

    Private Function GetUntypedEnumerator() As IEnumerator Implements IEnumerable.GetEnumerator
        Return GetEnumerator()
    End Function
End Class
