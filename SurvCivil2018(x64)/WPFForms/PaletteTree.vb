Imports System.Windows
Imports System.Windows.Controls
Imports System.Windows.Controls.Primitives
Imports System.Windows.Input
Imports System.Windows.Media

Friend Module PaletteTree
    ' К отпусканию кнопки SelectedItemChanged уже добавил дочерние элементы.
    Friend Sub ExpandClickedBranch(sender As Object, e As MouseButtonEventArgs)
        Dim tree = DirectCast(sender, TreeView)
        Dim part = TryCast(e.OriginalSource, DependencyObject)
        While part IsNot Nothing AndAlso part IsNot tree
            If TypeOf part Is ButtonBase OrElse TypeOf part Is ScrollBar Then Return
            Dim node = TryCast(part, TreeViewItem)
            If node IsNot Nothing Then
                If node.IsSelected AndAlso node.HasItems Then node.IsExpanded = True
                Return
            End If
            If TypeOf part Is FrameworkContentElement Then
                part = DirectCast(part, FrameworkContentElement).Parent
            ElseIf TypeOf part Is Visual Then
                part = VisualTreeHelper.GetParent(part)
            Else
                Return
            End If
        End While
    End Sub
End Module
