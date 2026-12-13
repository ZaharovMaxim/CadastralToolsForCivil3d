Imports Autodesk.AutoCAD.ApplicationServices
Imports Autodesk.AutoCAD.DatabaseServices
Imports Autodesk.AutoCAD.Geometry

Public Class SubZoom
    ' Явные габариты позволяют приблизить в том числе точку в начале координат.
    Public Shared Sub Zoom(bounds As Extents3d, factor As Double)
        ApplyView(bounds, Nothing, factor)
    End Sub

    Public Shared Sub Zoom(pMin As Point3d, pMax As Point3d, pCenter As Point3d, dFactor As Double)
        If Not pCenter.Equals(Point3d.Origin) Then
            ApplyView(Nothing, pCenter, dFactor)
            Return
        End If
        Dim db = Application.DocumentManager.MdiActiveDocument.Database
        If pMin.Equals(Point3d.Origin) AndAlso pMax.Equals(Point3d.Origin) Then
            Dim paper = Not db.TileMode AndAlso CInt(Application.GetSystemVariable("CVPORT")) = 1
            pMin = If(paper, db.Pextmin, db.Extmin)
            pMax = If(paper, db.Pextmax, db.Extmax)
        End If
        Dim bounds As New Extents3d(pMin, pMin)
        bounds.AddPoint(pMax)
        ApplyView(bounds, Nothing, dFactor)
    End Sub

    Private Shared Sub ApplyView(bounds As Extents3d?, center As Point3d?, factor As Double)
        Dim ed = Application.DocumentManager.MdiActiveDocument.Editor
        Using view = ed.GetCurrentView()
            Dim toWorld = Matrix3d.Displacement(view.Target - Point3d.Origin) * Matrix3d.PlaneToWorld(view.ViewDirection)
            Dim toDisplay = (Matrix3d.Rotation(-view.ViewTwist, view.ViewDirection, view.Target) * toWorld).Inverse()
            Dim ratio = view.Width / view.Height
            Dim height = view.Height
            If center.HasValue Then
                Dim point = center.Value.TransformBy(toDisplay)
                view.CenterPoint = New Point2d(point.X, point.Y)
            Else
                Dim box = bounds.Value
                box.TransformBy(toDisplay)
                Dim lo = box.MinPoint, hi = box.MaxPoint
                view.CenterPoint = New Point2d((lo.X + hi.X) / 2, (lo.Y + hi.Y) / 2)
                Dim fit = Math.Max(hi.Y - lo.Y, (hi.X - lo.X) / ratio)
                If fit > Tolerance.Global.EqualPoint Then height = fit
            End If
            If factor > 0 Then
                view.Height = height * factor
                view.Width = height * factor * ratio
            End If
            ed.SetCurrentView(view)
        End Using
    End Sub
End Class
