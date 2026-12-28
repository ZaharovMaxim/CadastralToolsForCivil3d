Imports Autodesk.AutoCAD.DatabaseServices
Imports Autodesk.AutoCAD.Geometry
Imports NetTopologySuite.Geometries

''' <summary>Преобразует полилинии AutoCAD и геометрию NetTopologySuite в обоих направлениях.</summary>
Public Class AcadNetTopologySuite
    Private ReadOnly _db As Database
    Private Protected Const DefaultChordHeight As Double = 0.01 ' 1 см для чертежей в метрах
    Private Protected ReadOnly _geometryFactory As GeometryFactory

    ''' <summary>Для чтения геометрии база чертежа не требуется.</summary>
    Public Sub New()
        _geometryFactory = New GeometryFactory(New PrecisionModel(1000))
    End Sub

    ''' <summary>Задаёт базу для создания и обновления полилиний.</summary>
    ''' <param name="db">База целевого DWG. Должна оставаться открытой до завершения записи.</param>
    Public Sub New(db As Database)
        Me.New()
        _db = db
    End Sub

#Region "AutoCAD → NetTopologySuite"

    ''' <summary>Строит полигон только по замкнутому контуру. Для открытого или некорректного
    ''' контура возвращает Nothing. Повтор первой вершины также считается замыканием.</summary>
    ''' <param name="chordHeight">Допустимая высота хорды в единицах чертежа (по умолчанию 0,01 м).</param>
    Public Function CreatePolygon(ByVal polyline As Polyline,
                                  Optional chordHeight As Double = DefaultChordHeight) As Polygon
        Return PolygonFromPath(CreateLineString(polyline, chordHeight))
    End Function

    ''' <summary>Преобразует полилинию в LineString в мировой системе координат с сохранением Z.
    ''' Добавляет замыкающий сегмент только для замкнутой полилинии. Дуги заменяет хордами.</summary>
    ''' <param name="chordHeight">Допустимая высота хорды в единицах чертежа (по умолчанию 0,01 м).</param>
    Public Function CreateLineString(ByVal polyline As Polyline,
                                     Optional chordHeight As Double = DefaultChordHeight) As LineString
        If polyline Is Nothing OrElse Not ValidChordHeight(chordHeight) Then Return Nothing
        Dim count = polyline.NumberOfVertices
        If count < 2 Then Return Nothing
        Dim closed = polyline.Closed
        Dim vertices As New List(Of Coordinate)(count + 1)
        For i As Integer = 0 To count - 1
            vertices.Add(ToCoordinate(polyline.GetPoint3dAt(i)))
            If (closed OrElse i < count - 1) AndAlso polyline.GetBulgeAt(i) <> 0 Then
                Using arc = polyline.GetArcSegmentAt(i)
                    AddCurveInterior(vertices, arc, chordHeight)
                End Using
            End If
        Next
        Return CreatePath(vertices, closed)
    End Function

    ''' <summary>Создаёт линию по отрезку AutoCAD (сохраняет Z концов).</summary>
    Public Function CreateLineString(ByVal line As Line) As LineString
        If line Is Nothing Then Return Nothing
        Return CreatePath(New List(Of Coordinate) From {ToCoordinate(line.StartPoint), ToCoordinate(line.EndPoint)}, False)
    End Function

    ''' <summary>Преобразует тяжёлую 2D-полилинию в LineString в мировой системе координат с сохранением Z.
    ''' Дуги заменяет хордами с заданной высотой хорды. Замыкающий сегмент добавляется для замкнутой полилинии.</summary>
    ''' <param name="chordHeight">Допустимая высота хорды в единицах чертежа (по умолчанию 0,01 м).</param>
    Public Function CreateLineString(ByVal polyline As Polyline2d,
                                     Optional chordHeight As Double = DefaultChordHeight) As LineString
        If polyline Is Nothing OrElse Not ValidChordHeight(chordHeight) Then Return Nothing
        'через лёгкую полилинию: ConvertFrom корректно переводит дуги и сохраняет замыкание
        Using converted As New Polyline()
            'False — исходную Polyline2d не удаляем, ObjectId не переносим
            converted.ConvertFrom(polyline, False)
            Return CreateLineString(converted, chordHeight)
        End Using
    End Function

#End Region

#Region "NetTopologySuite → AutoCAD"

    ''' <summary>Создаёт в пространстве модели внешний контур и отдельные полилинии для островков.
    ''' Если передан открытый для записи контур, изменяет его с сохранением ObjectId.</summary>
    ''' <param name="polygon">Полигон NTS в координатах чертежа. Используются X и Y.</param>
    ''' <param name="ringPolyline">Внешняя полилиния из целевого DWG. При Nothing возвращает новую по ссылке.</param>
    ''' <returns>Внешняя полилиния или Nothing при отсутствии базы, пустом полигоне
    ''' либо недоступном для записи контуре. Идентификаторы островков выдаёт вторая перегрузка.</returns>
    Public Function createPolylineByPolygon(ByVal polygon As Polygon,
                                            Optional ByRef ringPolyline As Polyline = Nothing) As Polyline
        Return createPolylineByPolygon(polygon, ringPolyline, Nothing)
    End Function

    ''' <summary>Строит полигон и добавляет ObjectId островков в порядке внутренних колец.
    ''' Существующие островки обрабатывает вызывающая команда.</summary>
    ''' <param name="polygon">Полигон NTS. Каждое внутреннее кольцо становится отдельной полилинией.</param>
    ''' <param name="ringPolyline">Nothing для создания или открытый для записи внешний контур из той же базы.</param>
    ''' <param name="islandIds">Список для добавления ObjectId новых островков. Можно передать Nothing.</param>
    ''' <returns>Внешний контур. При отсутствии базы, пустой геометрии или невозможности
    ''' записать вершины возвращает Nothing. Ошибки AutoCAD передаются вызывающей команде.</returns>
    ''' <remarks>Записывает все кольца в одной транзакции. Островки наследуют оформление контура.
    ''' Для последующего редактирования откройте объекты по ObjectId в своей транзакции.</remarks>
    Public Function createPolylineByPolygon(ByVal polygon As Polygon, ByRef ringPolyline As Polyline,
                                            ByVal islandIds As List(Of ObjectId)) As Polyline
        If _db Is Nothing OrElse _db.IsDisposed OrElse polygon Is Nothing OrElse polygon.IsEmpty Then Return Nothing
        If ringPolyline IsNot Nothing AndAlso (Not ringPolyline.IsWriteEnabled OrElse
            Not _db.Equals(ringPolyline.Database)) Then Return Nothing

        Dim outline = ringPolyline
        Dim createdIds As New List(Of ObjectId)(polygon.NumInteriorRings)
        Using tr As Transaction = _db.TransactionManager.StartTransaction()
            Dim blocks = DirectCast(tr.GetObject(_db.BlockTableId, OpenMode.ForRead), BlockTable)
            Dim model = DirectCast(tr.GetObject(blocks(BlockTableRecord.ModelSpace), OpenMode.ForWrite), BlockTableRecord)
            If outline Is Nothing Then outline = AppendPolyline(tr, model)
            If Not UpdatePolylineVertices(outline, polygon.ExteriorRing.Coordinates, True) Then Return Nothing

            For i As Integer = 0 To polygon.NumInteriorRings - 1
                Dim island = AppendPolyline(tr, model)
                If Not UpdatePolylineVertices(island, polygon.GetInteriorRingN(i).Coordinates, True) Then Return Nothing
                island.LayerId = outline.LayerId
                island.ColorIndex = outline.ColorIndex
                island.LinetypeId = outline.LinetypeId
                island.LinetypeScale = outline.LinetypeScale
                island.LineWeight = outline.LineWeight
                createdIds.Add(island.ObjectId)
            Next
            tr.Commit()
        End Using

        ringPolyline = outline
        If islandIds IsNot Nothing Then islandIds.AddRange(createdIds)
        Return outline
    End Function

    ''' <summary>Создаёт в пространстве модели полилинию из LineString.
    ''' Если передан открытый для записи объект, изменяет его с сохранением ObjectId.</summary>
    ''' <param name="line">Линия NTS в координатах чертежа. Используются X и Y.
    ''' Совпадение первой и последней точек заменяется признаком Closed.</param>
    ''' <param name="targetPolyline">Существующая полилиния из целевого DWG. При Nothing создаёт новую по ссылке.</param>
    ''' <returns>Полилиния или Nothing при отсутствии базы, пустой геометрии
    ''' либо недоступном для записи объекте.</returns>
    ''' <remarks>Для последующего редактирования откройте объект по ObjectId в своей транзакции.</remarks>
    Public Function createPolylineByLineString(ByVal line As LineString,
                                               Optional ByRef targetPolyline As Polyline = Nothing) As Polyline
        If _db Is Nothing OrElse _db.IsDisposed OrElse line Is Nothing OrElse line.IsEmpty Then Return Nothing
        If targetPolyline IsNot Nothing AndAlso (Not targetPolyline.IsWriteEnabled OrElse
            Not _db.Equals(targetPolyline.Database)) Then Return Nothing

        Using tr As Transaction = _db.TransactionManager.StartTransaction()
            Dim blocks = DirectCast(tr.GetObject(_db.BlockTableId, OpenMode.ForRead), BlockTable)
            Dim model = DirectCast(tr.GetObject(blocks(BlockTableRecord.ModelSpace), OpenMode.ForWrite), BlockTableRecord)
            Dim pl = targetPolyline
            If pl Is Nothing Then pl = AppendPolyline(tr, model)
            If Not UpdatePolylineVertices(pl, line.Coordinates, line.IsClosed) Then Return Nothing
            tr.Commit()
            targetPolyline = pl
            Return pl
        End Using
    End Function

    ''' <summary>Обновляет полилинию по Handle из StructureElement в LineString.UserData.
    ''' Поиск ограничен базой, переданной в конструктор. Новый объект не создаётся.</summary>
    ''' <param name="line">Линия NTS с Handle полилинии в StructureElement.IdObject.
    ''' Признак замыкания определяется по совпадению первой и последней точек.</param>
    ''' <returns>True после записи вершин. False, если нет базы, геометрии или данных объекта,
    ''' Handle не найден, объект не является полилинией либо недостаточно вершин.</returns>
    Public Function UpdatePolylineFromLineString(ByVal line As LineString) As Boolean
        If _db Is Nothing OrElse _db.IsDisposed OrElse line Is Nothing OrElse line.IsEmpty Then Return False
        Dim data = TryCast(line.UserData, CadastralTools.StructureElement)
        If data Is Nothing Then Return False

        Using tr As Transaction = _db.TransactionManager.StartTransaction()
            Dim id As ObjectId = AcadDataBase.getObjectIDByHandle(data.IdObject, tr, _db)
            If id.IsNull Then Return False
            Dim target = TryCast(tr.GetObject(id, OpenMode.ForWrite), Polyline)
            If target Is Nothing OrElse Not UpdatePolylineVertices(target, line.Coordinates, line.IsClosed) Then Return False
            tr.Commit()
        End Using
        Return True
    End Function

#End Region

#Region "Вспомогательные методы"

    ''' <summary>Создаёт пустую полилинию с настройками целевого чертежа и регистрирует её в транзакции.</summary>
    ''' <param name="tr">Транзакция, в которой вызывающий метод заполнит вершины.</param>
    ''' <param name="model">Открытая для записи запись пространства модели.</param>
    ''' <returns>Новая полилиния с присвоенным ObjectId.</returns>
    Private Function AppendPolyline(tr As Transaction, model As BlockTableRecord) As Polyline
        Dim pl As New Polyline()
        pl.SetDatabaseDefaults(_db)
        model.AppendEntity(pl)
        tr.AddNewlyCreatedDBObject(pl, True)
        Return pl
    End Function

    ''' <summary>Записывает прямолинейные сегменты в существующую полилинию.
    ''' Повтор первой координаты кольца заменяет признаком Closed.</summary>
    ''' <param name="target">Открытая для записи полилиния. Сохраняет ObjectId и оформление.</param>
    ''' <param name="coords">Координаты NTS в порядке обхода. У кольца последняя точка повторяет первую.</param>
    ''' <param name="closed">True для замкнутого контура, False для разомкнутой линии.</param>
    ''' <returns>False, если после исключения замыкающей точки осталось меньше двух вершин.</returns>
    Private Shared Function UpdatePolylineVertices(target As Polyline, coords As Coordinate(), closed As Boolean) As Boolean
        Dim count = coords.Length - If(closed, 1, 0)
        If count < 2 Then Return False

        While target.NumberOfVertices > count
            target.RemoveVertexAt(target.NumberOfVertices - 1)
        End While
        For i As Integer = 0 To count - 1
            Dim pt As New Point2d(coords(i).X, coords(i).Y)
            If i < target.NumberOfVertices Then
                target.SetPointAt(i, pt)
                If target.GetBulgeAt(i) <> 0 Then target.SetBulgeAt(i, 0)
            Else
                target.AddVertexAt(i, pt, 0, 0, 0)
            End If
        Next
        target.Closed = closed
        Return True
    End Function

    Private Protected Shared Function ValidChordHeight(value As Double) As Boolean
        Return value > 0 AndAlso Not Double.IsInfinity(value)
    End Function

    Private Protected Function CreatePath(vertices As List(Of Coordinate), closed As Boolean) As LineString
        If vertices.Count < 2 Then Return Nothing
        If closed AndAlso Not vertices(0).Equals2D(vertices.Last()) Then vertices.Add(vertices(0).Copy())
        Dim path = _geometryFactory.CreateLineString(vertices.ToArray())
        If path.Length <= 0 Then Return Nothing
        Return path
    End Function

    Private Protected Shared Function PolygonFromPath(path As LineString) As Polygon
        If path Is Nothing OrElse Not path.IsClosed OrElse path.NumPoints < 4 Then Return Nothing
        Try
            Return CadastralTools.FuncNetTopologySuite.BuildZonePolygon(path, Array.Empty(Of LineString)())
        Catch ex As ArgumentException
            ' Вырожденные и самопересекающиеся границы не образуют корректный полигон.
            Return Nothing
        End Try
    End Function

    ' В NTS нет дуг. Вставляем только промежуточные точки с заданной высотой хорды.
    ' Концы берём непосредственно из примитива, чтобы не смещать стыки соседних сегментов.
    Private Protected Shared Sub AddCurveInterior(vertices As List(Of Coordinate), curve As Curve3d, chordHeight As Double)
        Using bounds = curve.GetInterval()
            Dim samples = curve.GetSamplePoints(bounds.LowerBound, bounds.UpperBound, chordHeight)
            Try
                For i As Integer = 1 To samples.Length - 2
                    vertices.Add(ToCoordinate(samples(i).Point))
                Next
            Finally
                For Each sample In samples
                    sample.Dispose()
                Next
            End Try
        End Using
    End Sub

    Private Protected Shared Function ToCoordinate(pt As Point3d) As Coordinate
        Return New CoordinateZ(pt.X, pt.Y, pt.Z)
    End Function

#End Region
End Class