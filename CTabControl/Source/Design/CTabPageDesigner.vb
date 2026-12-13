Imports System.Collections
Imports System.ComponentModel
Imports System.ComponentModel.Design
Imports System.Windows.Forms
Imports System.Windows.Forms.Design

''' <summary>Allows ordinary WinForms controls to be dropped inside a page.</summary>
Public Class CTabPageDesigner
    Inherits ParentControlDesigner

    Public Overrides Function CanBeParentedTo(ParentDesigner As IDesigner) As Boolean
        Return TypeOf ParentDesigner Is CTabControlDesigner
    End Function

    Public Overrides ReadOnly Property SelectionRules As SelectionRules
        Get
            Return SelectionRules.Visible
        End Get
    End Property

    Protected Overrides Sub PreFilterProperties(Properties As IDictionary)
        MyBase.PreFilterProperties(Properties)
        For Each Name As String In New String() {"Dock", "Anchor", "Location", "Size", "AutoSize", "AutoSizeMode", "MinimumSize", "MaximumSize", "Visible", "TabStop"}
            Dim Descriptor = TryCast(Properties(Name), PropertyDescriptor)
            If Descriptor IsNot Nothing Then
                Properties(Name) = TypeDescriptor.CreateProperty(Descriptor.ComponentType, Descriptor, BrowsableAttribute.No, DesignerSerializationVisibilityAttribute.Hidden)
            End If
        Next
    End Sub
End Class
