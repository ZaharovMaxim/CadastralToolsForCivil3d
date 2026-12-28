Imports Autodesk.AutoCAD.ApplicationServices
Imports Autodesk.AutoCAD.DatabaseServices
Imports Autodesk.AutoCAD.Geometry
Imports Autodesk.Civil.ApplicationServices
Imports Autodesk.Civil.DatabaseServices

Public Class SurfaceFunction
    ''' <summary>
    ''' Функция ищет поверхность по ее имени
    ''' </summary>
    ''' <param name="db">Чертеж dwg.</param>
    ''' <param name="name">Имя поверхности.</param>
    ''' <returns>Возвращает объект типа TinSurface или Nothing.</returns>
    Public Shared Function getTinSurface(ByVal name As String, Optional ByRef db As Database = Nothing) As TinSurface
        Dim result As TinSurface = Nothing
        Dim CivilDoc As CivilDocument = Nothing
        If IsNothing(db) = True Then
            Dim acDoc As Document = Application.DocumentManager.MdiActiveDocument
            If IsNothing(acDoc) = False Then
                db = acDoc.Database
                CivilDoc = Autodesk.Civil.ApplicationServices.CivilApplication.ActiveDocument()
            End If
        Else
            CivilDoc = CivilDocument.GetCivilDocument(db)
        End If
        If IsNothing(CivilDoc) = False And IsNothing(db) = False Then
            Using acTrans As Transaction = db.TransactionManager.StartTransaction()
                'получаем все трассы чертежа
                Dim collSurf As ObjectIdCollection = CivilDoc.GetSurfaceIds
                If IsNothing(collSurf) = False Then
                    If collSurf.Count > 0 Then
                        For Each idSurf As ObjectId In collSurf
                            Dim acSurfTemp As TinSurface = TryCast(acTrans.GetObject(idSurf, OpenMode.ForRead), TinSurface)
                            If IsNothing(acSurfTemp) = False Then
                                'точное сравнение без учета регистра (name может содержать символы шаблона Like)
                                If String.Equals(acSurfTemp.Name, name, StringComparison.OrdinalIgnoreCase) Then
                                    result = acSurfTemp
                                    Exit For
                                End If
                            End If
                        Next
                    End If
                End If
            End Using
        End If
        Return result
    End Function

    ''' <summary>
    ''' Возвращает отметку поверхности TIN в заданной точке.
    ''' Если точка находится вне границ поверхности, берётся отметка ближайшей вершины TIN.
    ''' </summary>
    ''' <param name="point">Точка в плане (X, Y).</param>
    ''' <param name="tinSurface">Поверхность TIN (объект TinSurface).</param>
    ''' <returns>Отметка Z или 0, если поверхность не задана.</returns>
    Public Shared Function getElevationPoint(ByVal point As Point2d, ByVal tinSurface As TinSurface) As Double
        Dim result As Double = 0
        If IsNothing(tinSurface) Then Return result
        Try
            result = tinSurface.FindElevationAtXY(point.X, point.Y)
        Catch ex As Autodesk.Civil.PointNotOnEntityException
            'точка вне границ поверхности — ищем ближайшую вершину
        End Try
        'отметка ближайшей вершины TIN
        Dim minDist As Double = Double.MaxValue
        Dim elevNearest As Double = 0
        For Each vertex As TinSurfaceVertex In tinSurface.Vertices
            Dim dx As Double = vertex.Location.X - point.X
            Dim dy As Double = vertex.Location.Y - point.Y
            Dim dist As Double = dx * dx + dy * dy
            If dist < minDist Then
                minDist = dist
                elevNearest = vertex.Location.Z
            End If
        Next
        result = elevNearest
        Return result
    End Function
End Class
